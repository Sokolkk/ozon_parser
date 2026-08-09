import os
import re
import json
import html
from collections import Counter
from dataclasses import dataclass
from typing import Optional
from bs4 import BeautifulSoup


STOP_WORDS = {
    'для', 'with', 'с', 'в', 'на', 'и', 'из', 'под', 'k', 'по', 'за', 'от', 'со', 'без', 'у', 'о', 'же', 'то',
    'черный', 'белый', 'красный', 'синий', 'зеленый', 'желтый', 'серый', 'золотой', 'pink', 'black',
    'шт', 'pcs', 'pack', 'упаковка', 'набор', 'комплект', 'товар', 'оригинал', 'original', 'новые',
    'мм', 'см', 'кг', 'г', 'v', 'w', 'а', 'б', 'в', 'г', 'д', 'е', 'икс', 'про', 'pro', 'max', 'plus'
}

AD_KEYWORDS = [
    'реклама', 'спонсор', 'erid', 'продвижение', 'промо',
    'продвижение в поиске', 'трафарет', 'trafaret',
]


@dataclass
class OzonProduct:
    title: str = ""
    reviews: int = 1
    price: Optional[int] = None
    old_price: Optional[int] = None
    position: int = 0
    is_sponsored: bool = False
    rating: Optional[float] = None
    seller_id: Optional[str] = None
    product_id: Optional[str] = None
    seller_name: Optional[str] = None
    brand_name: Optional[str] = None


_PRICE_CLEAN_RE = re.compile(r'[^\d]')

# &#8239; (narrow no-break), &#xa0;, &#x202f;, regular space
_PRICE_TEXT_CLEAN = re.compile(r'\s+|[ \s]')


def _parse_price_text(raw: str) -> Optional[int]:
    cleaned = _PRICE_TEXT_CLEAN.sub('', raw)
    cleaned = _PRICE_CLEAN_RE.sub('', cleaned)
    try:
        val = int(cleaned)
        return val if val > 0 else None
    except (ValueError, TypeError):
        return None


class OzonParser:

    def __init__(self, file_path: str):
        self.file_path = file_path
        self.products: list[OzonProduct] = []
        self.mode: str = "seller"
        self._html = ""
        self._default_seller: Optional[str] = None
        self._parse()

    # ------------------------------------------------------------------
    # Main parse — tries multiple extraction strategies
    # ------------------------------------------------------------------
    def _parse(self):
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"Файл {self.file_path} не найден.")

        with open(self.file_path, "r", encoding="utf-8") as f:
            self._html = f.read()

        self._extract_default_seller()

        page_type = self._extract_page_type()

        # Strategy 1: tileGridDesktop (main product grid — prices, reviews, rating)
        tile_products = self._parse_from_tile_grid()

        # Strategy 1b: JSON data file (from scraper's DOM extraction)
        json_products = self._parse_from_json_file()

        # Strategy 2: skuGrid (shelf/recommendations — useful for SERP pages)
        sku_products: list[OzonProduct] = []
        if page_type != "seller":
            sku_products = self._parse_state_products(
                pattern=r'<div[^>]*id="state-skuGrid[^"]*"[^>]*data-state="([^"]+)"',
                products_key="productContainer",
                state_key="state",
            )

        # Strategy 3: HTML <a> links (SEO skeleton — titles + IDs always present)
        html_products = self._parse_from_html_links()

        # Merge by product_id: tileGrid > JSON > HTML
        by_id: dict[str, OzonProduct] = {}
        for p in html_products:
            key = p.product_id or p.title
            if key:
                by_id[key] = p
        for p in json_products:
            key = p.product_id or p.title
            if key and key in by_id:
                existing = by_id[key]
                if p.price is not None:
                    existing.price = p.price
                if p.old_price is not None:
                    existing.old_price = p.old_price
                if p.reviews > 1:
                    existing.reviews = p.reviews
                if p.rating is not None:
                    existing.rating = p.rating
                if p.seller_name and not existing.seller_name:
                    existing.seller_name = p.seller_name
                if p.brand_name and not existing.brand_name:
                    existing.brand_name = p.brand_name
                if p.is_sponsored:
                    existing.is_sponsored = True
            elif key:
                by_id[key] = p
        for p in sku_products:
            if p.product_id and p.product_id in by_id:
                existing = by_id[p.product_id]
                if p.price is not None:
                    existing.price = p.price
                if p.old_price is not None:
                    existing.old_price = p.old_price
                if p.reviews > 1:
                    existing.reviews = p.reviews
                if p.rating is not None:
                    existing.rating = p.rating
                if p.seller_name and not existing.seller_name:
                    existing.seller_name = p.seller_name
                if p.brand_name and not existing.brand_name:
                    existing.brand_name = p.brand_name
            elif p.product_id:
                by_id[p.product_id] = p
        for p in tile_products:
            key = p.product_id or p.title
            if p.product_id and p.product_id in by_id:
                existing = by_id[p.product_id]
                existing.price = p.price or existing.price
                existing.old_price = p.old_price or existing.old_price
                existing.reviews = p.reviews if p.reviews > 1 else existing.reviews
                existing.rating = p.rating or existing.rating
                existing.seller_name = p.seller_name or existing.seller_name
                existing.brand_name = p.brand_name or existing.brand_name
            elif key:
                by_id[key] = p

        products = list(by_id.values())

        seen = set()
        unique = []
        for p in products:
            key = (p.title or "").lower().strip()
            if key and key not in seen and len(key) >= 10:
                seen.add(key)
                unique.append(p)

        if self._default_seller:
            for p in unique:
                if not p.seller_name:
                    p.seller_name = self._default_seller

        self.products = unique
        self._detect_mode()

    def _extract_page_type(self) -> str:
        m = re.search(r'"pageType"\s*:\s*"([^"]+)"', self._html)
        return m.group(1) if m else "seller"

    def _extract_default_seller(self):
        m = re.search(
            r'<div[^>]*id="state-sellerTransparency[^"]*"[^>]*data-state="([^"]+)"',
            self._html,
        )
        if m:
            try:
                raw = html.unescape(m.group(1))
                st = json.loads(raw)
                title = st.get("title", {})
                name = title.get("text", "")
                if name:
                    self._default_seller = name
            except Exception:
                pass
        if not self._default_seller:
            seo_m = re.search(r'<h1[^>]*>(.*?)</h1>', self._html)
            if seo_m:
                self._default_seller = seo_m.group(1).strip()

    # ------------------------------------------------------------------
    # Strategy 0: JSON data file from scraper DOM extraction
    # ------------------------------------------------------------------
    def _parse_from_json_file(self) -> list[OzonProduct]:
        json_path = self.file_path.replace(".html", "_data.json")
        if not os.path.exists(json_path):
            return []
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                raw = json.load(f)
        except Exception:
            return []

        products: list[OzonProduct] = []
        for pos, item in enumerate(raw, 1):
            p = OzonProduct(position=pos)
            p.product_id = str(item.get("id", ""))
            p.title = str(item.get("title", ""))
            p.price = item.get("price")
            p.old_price = item.get("old_price")
            p.reviews = int(item.get("reviews", 1))
            p.rating = item.get("rating")
            if p.rating is not None:
                p.rating = float(p.rating)
            p.is_sponsored = bool(item.get("is_sponsored", False))
            if p.title and len(p.title) >= 10:
                products.append(p)
        return products

    # ------------------------------------------------------------------
    # Strategy 1: state-tileGridDesktop (primary — contains ALL data)
    # ------------------------------------------------------------------
    def _parse_from_tile_grid(self) -> list[OzonProduct]:
        return self._parse_state_products(
            pattern=r'<div[^>]*id="state-tileGridDesktop[^"]*"[^>]*data-state="([^"]+)"',
            products_key=None,
            state_key="mainState",
        )

    def _parse_state_products(self, pattern, products_key, state_key) -> list[OzonProduct]:
        m = re.search(pattern, self._html, re.DOTALL)
        if not m:
            return []
        raw = html.unescape(m.group(1))
        try:
            state = json.loads(raw)
        except Exception:
            return []

        items = state.get("items") if products_key is None else (
            state.get(products_key, {}).get("products", [])
        )
        if not items:
            return []

        products: list[OzonProduct] = []
        for pos, item in enumerate(items, 1):
            p = OzonProduct(position=pos)
            p.product_id = str(item.get("id") or item.get("skuId") or "")
            p.is_sponsored = bool(item.get("isSponsored", item.get("isAd", False)))
            # Also check raw JSON for ad markers (erid, advert fields)
            if not p.is_sponsored:
                raw_item = json.dumps(item, ensure_ascii=False).lower()
                if any(kw in raw_item for kw in ('advert', 'erid', 'sponsored')):
                    p.is_sponsored = True

            # Action link
            action = item.get("action", {})
            link = action.get("link", item.get("link", ""))

            # Parse main widgets (mainState or state)
            widgets = item.get(state_key, [])
            for w in widgets:
                wtype = w.get("type", "")
                wdata = w.get(wtype, {})

                if wtype == "priceV2":
                    price_arr = wdata.get("price", [])
                    for pe in price_arr:
                        style = pe.get("textStyle", "")
                        val = _parse_price_text(pe.get("text", ""))
                        if val and style == "ORIGINAL_PRICE":
                            p.old_price = val
                        elif val and not p.price:
                            p.price = val

                elif wtype in ("textDS", "textAtom"):
                    text = wdata.get("text", "")
                    wid = w.get("id", "")
                    test_info = wdata.get("testInfo", {})
                    auto_id = test_info.get("automatizationId", "")
                    if wid == "name" or "tile-name" in auto_id:
                        p.title = text
                    elif any(kw in text.lower() for kw in ["отзыв", "звезд", "рейтинг"]):
                        pass  # labelList handles these

                elif wtype == "labelListV2":
                    p.rating, p.reviews = self._parse_label_list_v2(wdata)

                elif wtype == "labelList":
                    p.rating, p.reviews = self._parse_label_list_v1(wdata)

                    # Check for seller in label items
                    for item_label in wdata.get("items", []):
                        txt = item_label.get("text", item_label.get("title", ""))
                        if txt and "продавец" in txt.lower():
                            # Sometimes seller follows this text
                            pass

                elif wtype == "sellerInfoV2" or "seller" in wtype.lower():
                    seller_name = wdata.get("name", wdata.get("sellerName", wdata.get(
                        "title", wdata.get("text", "")
                    )))
                    if seller_name:
                        p.seller_name = str(seller_name)

            # Finalise title
            if not p.title:
                p.title = item.get("title", item.get("name", item.get("text", "")))
            if not p.title:
                # Extract from action link
                p.title = re.sub(r'[/\-]', ' ', link).strip()
            p.title = p.title.strip()

            if p.title and len(p.title) >= 10:
                products.append(p)

        return products

    # ------------------------------------------------------------------
    # Label list parsing
    # ------------------------------------------------------------------
    def _parse_label_list_v2(self, data: dict) -> tuple[Optional[float], int]:
        rating: Optional[float] = None
        reviews: int = 1
        items = data.get("items", [])
        text_values = []
        for it in items:
            ttype = it.get("type", "")
            if ttype == "text":
                text_values.append(it.get("text", {}).get("text", ""))
        for tv in text_values:
            # Rating: "4.9"
            rmatch = re.match(r'^(\d[.,]\d)$', tv.strip())
            if rmatch:
                try:
                    rating = float(rmatch.group(1).replace(',', '.'))
                except ValueError:
                    pass
            # Reviews: "32 отзыва"
            rev_match = re.search(r'(\d+)\s*отзыв', tv, re.IGNORECASE)
            if rev_match:
                try:
                    reviews = int(rev_match.group(1))
                except ValueError:
                    pass
        return rating, reviews

    def _parse_label_list_v1(self, data: dict) -> tuple[Optional[float], int]:
        rating: Optional[float] = None
        reviews: int = 1
        items = data.get("items", [])
        for it in items:
            txt = it.get("text", "")
            # "4.9"
            rmatch = re.match(r'^(\d[.,]\d)$', txt.strip())
            if rmatch:
                try:
                    rating = float(rmatch.group(1).replace(',', '.'))
                except ValueError:
                    pass
            rev_match = re.search(r'(\d+)\s*отзыв', txt, re.IGNORECASE)
            if rev_match:
                try:
                    reviews = int(rev_match.group(1))
                except ValueError:
                    pass
        return rating, reviews

    # ------------------------------------------------------------------
    # Strategy 3: HTML <a> links (SEO skeleton fallback)
    # ------------------------------------------------------------------
    def _parse_from_html_links(self) -> list[OzonProduct]:
        soup = BeautifulSoup(self._html, 'html.parser')
        product_links = soup.find_all('a', href=re.compile(r'/product/'))

        products: list[OzonProduct] = []
        for pos, link in enumerate(product_links, 1):
            product = OzonProduct(position=pos)
            product.title = self._extract_title(link)
            if not product.title or len(product.title) < 10:
                continue

            link_html = str(link)
            product.reviews = self._extract_reviews(link_html)
            product.price = self._extract_price(link_html)
            product.old_price = self._extract_old_price(link_html)
            product.is_sponsored = self._check_sponsored(link_html)
            product.product_id = self._extract_product_id(link.get('href', ''))
            product.seller_name = self._extract_seller_name(link_html)
            product.brand_name = self._extract_brand_name(product.title, link_html)
            products.append(product)

        return products

    # ------------------------------------------------------------------
    # Individual field extractors (for HTML-only fallback)
    # ------------------------------------------------------------------
    def _extract_title(self, card) -> str:
        for el in card.find_all(['span', 'div'], recursive=True):
            txt = el.get_text(strip=True)
            cls = ' '.join(el.get('class', []))
            if 'tsBody' in cls and len(txt) >= 10:
                return txt
        for el in card.find_all(['span', 'div'], recursive=True):
            txt = el.get_text(strip=True)
            if len(txt) >= 10:
                return txt
        return ""

    def _extract_reviews(self, html: str) -> int:
        for pat in [
            r'(\d+)\s*отзыв',
            r'"reviewsCount"\s*:\s*(\d+)',
            r'"reviewCount"\s*:\s*(\d+)',
        ]:
            m = re.search(pat, html, re.IGNORECASE)
            if m:
                try:
                    return int(m.group(1))
                except ValueError:
                    continue
        return 1

    def _extract_price(self, html: str) -> Optional[int]:
        for pat in [
            r'(\d[\d\s\u2009\xa0\u202f ]*)\s*₽',
            r'"price"\s*:\s*"?(\d+)"?',
            r'"finalPrice"\s*:\s*(\d+)',
        ]:
            m = re.search(pat, html)
            if m:
                raw = m.group(1)
                val = _parse_price_text(raw)
                if val and val > 0:
                    return val
        return None

    def _extract_old_price(self, html: str) -> Optional[int]:
        for pat in [
            r'"oldPrice"\s*:\s*"?(\d+)"?',
            r'"basePrice"\s*:\s*(\d+)',
            r'"originalPrice"\s*:\s*(\d+)',
        ]:
            m = re.search(pat, html)
            if m:
                raw = m.group(1)
                val = _parse_price_text(raw)
                if val and val > 0:
                    return val
        return None

    def _check_sponsored(self, html: str) -> bool:
        lower = html.lower()
        return any(kw in lower for kw in AD_KEYWORDS)

    def _extract_rating(self, html: str) -> Optional[float]:
        for pat in [
            r'"rating"\s*:\s*([\d.]+)',
            r'"averageRating"\s*:\s*([\d.]+)',
        ]:
            m = re.search(pat, html)
            if m:
                try:
                    return float(m.group(1).replace(',', '.'))
                except ValueError:
                    continue
        return None

    def _extract_product_id(self, href: str) -> Optional[str]:
        m = re.search(r'/product/(?:[^/]+-)?(\d+)/?', href)
        return m.group(1) if m else None

    def _extract_seller_name(self, html: str) -> Optional[str]:
        for pat in [
            r'Продавец[:\s]*([^<]{2,40})',
            r'"sellerName"\s*:\s*"([^"]+)"',
            r'"seller_name"\s*:\s*"([^"]+)"',
            r'"seller"\s*:\s*"([^"]+)"',
        ]:
            m = re.search(pat, html, re.IGNORECASE)
            if m:
                name = m.group(1).strip().rstrip('.,!?')
                if 2 <= len(name) <= 60:
                    return name
        return None

    def _extract_brand_name(self, title: str, html: str) -> Optional[str]:
        for pat in [
            r'Бренд[:\s]*([^<]{2,40})',
            r'"brandName"\s*:\s*"([^"]+)"',
            r'"brand"\s*:\s*"([^"]+)"',
        ]:
            m = re.search(pat, html, re.IGNORECASE)
            if m:
                name = m.group(1).strip().rstrip('.,!?')
                if 2 <= len(name) <= 40:
                    return name
        words = title.strip().split()
        if words and len(words[0]) > 1 and not words[0][0].islower():
            return words[0]
        return None

    # ------------------------------------------------------------------
    # NUXT state fallback
    # ------------------------------------------------------------------
    def _parse_from_nuxt_state(self) -> list[OzonProduct]:
        m = re.search(r"window\.__NUXT__\.state='(.*?)';", self._html, re.DOTALL)
        if not m:
            return []
        try:
            raw = m.group(1).encode().decode('unicode_escape')
            state = json.loads(raw)
        except Exception:
            return []

        products: list[OzonProduct] = []
        layout = state.get('layout', [])

        def _walk(node, depth=0):
            if depth > 8:
                return
            params_raw = node.get('params', '{}')
            if isinstance(params_raw, str) and len(params_raw) > 50:
                try:
                    params = json.loads(params_raw)
                    if isinstance(params, dict):
                        for arr_key in ('items', 'products'):
                            arr = params.get(arr_key, [])
                            for item in arr:
                                p = OzonProduct()
                                p.title = item.get('title', item.get('name', ''))
                                p.reviews = int(item.get('reviewsCount', item.get('reviewCount', 1)))
                                p.price = item.get('price', item.get('finalPrice'))
                                p.is_sponsored = bool(item.get('isSponsored', item.get('isAd', False)))
                                p.product_id = str(item.get('id', ''))
                                p.seller_name = item.get('sellerName', item.get('seller_name', item.get('seller')))
                                p.brand_name = item.get('brandName', item.get('brand'))
                                if p.title:
                                    products.append(p)
                except (json.JSONDecodeError, TypeError):
                    pass
            for ph in node.get('placeholders', []):
                for child in ph.get('widgets', []):
                    _walk(child, depth + 1)

        for item in layout:
            _walk(item)

        return products

    # ------------------------------------------------------------------
    # Mode detection
    # ------------------------------------------------------------------
    def _detect_mode(self):
        page_type = "seller"
        m = re.search(r'"pageType"\s*:\s*"([^"]+)"', self._html)
        if m:
            page_type = m.group(1)
        has_ads = any(p.is_sponsored for p in self.products)
        self.mode = "search" if (page_type in ("search", "catalog") or has_ads) else "seller"

    # ==================================================================
    # ANALYSES
    # ==================================================================

    def analyze_abc(self) -> list[dict]:
        if not self.products:
            return []
        sorted_products = sorted(self.products, key=lambda x: x.reviews, reverse=True)
        total_reviews = sum(p.reviews for p in sorted_products)
        cumulative = 0
        results = []
        for p in sorted_products:
            cumulative += p.reviews
            share = (p.reviews / total_reviews * 100) if total_reviews > 0 else 0
            cum_share = (cumulative / total_reviews * 100) if total_reviews > 0 else 0
            if cum_share <= 80:
                cat = 'A'
            elif cum_share <= 95:
                cat = 'B'
            else:
                cat = 'C'
            results.append({
                'title': p.title, 'reviews': p.reviews,
                'share': round(share, 2), 'cumulative_share': round(cum_share, 2),
                'category': cat, 'price': p.price, 'is_sponsored': p.is_sponsored,
            })
        return results

    def analyze_frequency(self, top_n=50) -> list[tuple[str, int]]:
        if not self.products:
            return []
        ww: Counter = Counter()
        for item in self.products:
            words = re.findall(r'\b[a-zA-Zа-яА-ЯёЁ0-9-]+\b', item.title.lower())
            clean = [w for w in words if w not in STOP_WORDS and len(w) > 2]
            for w in clean:
                ww[w] += item.reviews
        return ww.most_common(top_n)

    def analyze_summary(self) -> dict:
        if not self.products:
            return {}
        total_items = len(self.products)
        total_reviews = sum(p.reviews for p in self.products)
        avg_rev = round(total_reviews / total_items, 1) if total_items else 0
        prices = [p.price for p in self.products if p.price is not None]
        pwpc = len(prices)
        avg_price = round(sum(prices) / len(prices)) if prices else None
        pot_rev = avg_price * total_items if avg_price else None
        sp_count = sum(1 for p in self.products if p.is_sponsored)
        return {
            'total_items': total_items, 'total_reviews': total_reviews,
            'avg_reviews': avg_rev, 'products_with_price': pwpc,
            'avg_price': avg_price, 'potential_revenue': pot_rev,
            'sponsored_count': sp_count, 'mode': self.mode,
        }

    def analyze_ad_pressure(self) -> dict:
        if not self.products:
            return {}
        total = len(self.products)
        sp = [p for p in self.products if p.is_sponsored]
        org = [p for p in self.products if not p.is_sponsored]
        sc = len(sp)
        oc = len(org)
        ad_share = round(sc / total * 100, 2) if total else 0
        return {
            'total_items': total, 'sponsored_count': sc, 'organic_count': oc,
            'ad_share': ad_share,
            'ad_positions': [p.position for p in sp],
            'organic_positions': [p.position for p in org],
            'ad_items': [{'pos': p.position, 'title': p.title[:60]} for p in sp],
            'organic_items': [{'pos': p.position, 'title': p.title[:60]} for p in org],
        }

    def analyze_organic_top20(self) -> dict:
        organic = [p for p in self.products if not p.is_sponsored]
        top20 = organic[:20]
        if not top20:
            return {}
        revs = [p.reviews for p in top20]
        ratings = [p.rating for p in top20 if p.rating is not None]
        prices = [p.price for p in top20 if p.price is not None]
        sr = sorted(revs)
        n = len(sr)
        med = sr[n // 2] if n % 2 else (sr[n // 2 - 1] + sr[n // 2]) / 2
        min_r = sr[0] if sr else 0
        avg_r = round(sum(ratings) / len(ratings), 2) if ratings else None
        avg_p = round(sum(prices) / len(prices)) if prices else None
        return {
            'organic_total': len(organic), 'top20_count': len(top20),
            'median_reviews': med, 'min_reviews_top20': min_r,
            'avg_rating': avg_r, 'avg_price': avg_p,
            'items': [
                {'pos': p.position, 'title': p.title[:60], 'reviews': p.reviews,
                 'price': p.price, 'rating': p.rating}
                for p in top20
            ],
        }

    def analyze_price_corridors(self) -> dict:
        if not self.products:
            return {}
        org_prices = [p.price for p in self.products if not p.is_sponsored and p.price is not None]
        sp_prices = [p.price for p in self.products if p.is_sponsored and p.price is not None]
        all_p = org_prices + sp_prices

        def _med(lst):
            if not lst:
                return None
            s = sorted(lst)
            n = len(s)
            return s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2

        med_org = _med(org_prices)
        med_sp = _med(sp_prices)
        if all_p:
            sa = sorted(all_p)
            q1 = sa[len(sa) // 4]
            q3 = sa[3 * len(sa) // 4]
        else:
            q1 = q3 = 0

        def _seg(price):
            if price <= q1:
                return "Низкий"
            elif price <= q3:
                return "Средний"
            return "Высокий"

        segs = {"Низкий": 0, "Средний": 0, "Высокий": 0}
        for p in self.products:
            if p.price is not None:
                segs[_seg(p.price)] += 1

        return {
            'median_organic_price': med_org, 'median_sponsored_price': med_sp,
            'q1': q1, 'q3': q3,
            'organic_count': len(org_prices), 'sponsored_count': len(sp_prices),
            'segments': segs,
            'segment_items': [
                {'pos': p.position, 'title': p.title[:60], 'price': p.price,
                 'segment': _seg(p.price), 'is_sponsored': p.is_sponsored}
                for p in self.products if p.price is not None
            ],
        }

    def analyze_niche_audit(self) -> dict:
        if not self.products:
            return {}
        total = len(self.products)
        total_reviews = sum(p.reviews for p in self.products)

        # ================================================================
        # FILTER 1: Индекс монополии (CR3)
        # ================================================================
        seller_rev: Counter = Counter()
        brand_rev: Counter = Counter()
        for p in self.products:
            seller_rev[p.seller_name or "(неизвестный продавец)"] += p.reviews
            brand_rev[p.brand_name or "(неизвестный бренд)"] += p.reviews

        def _top_share(cnt, tr):
            top = cnt.most_common(5)
            return [{"name": n, "reviews": r, "share": round(r / tr * 100, 2) if tr else 0}
                    for n, r in top]

        top_sellers = _top_share(seller_rev, total_reviews)
        top_brands = _top_share(brand_rev, total_reviews)

        def _cr(lst, n):
            return round(sum(x["share"] for x in lst[:n]), 2)

        cr3 = _cr(top_sellers, 3)
        cr3_blocked = cr3 > 70
        if cr3_blocked:
            monopoly_verdict = "ЖЕСТКАЯ МОНОПОЛИЯ. Вход заблокирован лидерами. Высокий риск слива бюджета."
            monopoly_color = "red"
        elif cr3 >= 45:
            monopoly_verdict = "УМЕРЕННАЯ КОНКУРЕНЦИЯ. Рынок плотный. Потребуются серьезные вложения в рекламу."
            monopoly_color = "orange"
        else:
            monopoly_verdict = "ФРАГМЕНТИРОВАННЫЙ РЫНОК. Явных монополистов нет. Ниша идеальна для старта новичков."
            monopoly_color = "green"

        # ================================================================
        # FILTER 2: Молодая кровь (top-30 с <50 отзывов)
        # ================================================================
        top30 = sorted(self.products, key=lambda x: x.position)[:30]
        young_blood_count = sum(1 for p in top30 if p.reviews < 50)
        young_blood_share = round(young_blood_count / len(top30) * 100, 1) if top30 else 0
        if young_blood_share > 20:
            young_verdict = "Высокая динамика ниши. Ozon активно поднимает новые товары. Вход одобрен."
        else:
            young_verdict = "Ниша закостенела. Топ забит старыми карточками."

        # ================================================================
        # FILTER 3: Спрос (суммарные отзывы в выдаче)
        # ================================================================
        demand_ok = total_reviews >= 500
        demand_est_sales = total_reviews * 12  # 1 отзыв ~ 12 продаж (консервативно)

        # ================================================================
        # FILTER 4: Плотность логистики (цена/объём)
        # ================================================================
        HIGH_RISK_KW = [
            "набор", "комплект", "большой", "большая", "большое",
            "коробка", "оргстекло", "пластик", "дерево", "металл",
            "крупный", "тяжелый", "объемный", "габаритный",
            "ведро", "таз", "бак", "ящик", "контейнер",
        ]
        high_risk = 0
        for p in self.products:
            if p.price is not None and p.price < 800:
                if any(kw in p.title.lower() for kw in HIGH_RISK_KW):
                    high_risk += 1
        lhrp = round(high_risk / total * 100, 1) if total else 0

        all_prices = [p.price for p in self.products if p.price is not None]
        med_price = sorted(all_prices)[len(all_prices) // 2] if all_prices else None
        if med_price and med_price < 600:
            lv = ("Низкий средний чек. Логистика и трафареты Ozon могут съесть до 50% "
                  "от стоимости товара. Необходим строжайший расчет юнит-экономики.")
            lic = True
        else:
            lv = ""
            lic = False

        # ================================================================
        # КОМПОЗИТНЫЙ ВЕРДИКТ
        # ================================================================
        reasons = []
        if cr3_blocked:
            reasons.append("CR3 > 70% — монополия")
        if not demand_ok:
            reasons.append(f"Спрос низкий (всего {total_reviews} отзывов)")
        if lhrp > 15:
            reasons.append(f"{lhrp}% товаров с высоким логистическим риском")
        composite_verdict = "; ".join(reasons) if reasons else "Ниша пригодна для входа."

        return {
            'top_sellers': top_sellers, 'top_brands': top_brands,
            'cr3_sellers': cr3, 'cr5_sellers': _cr(top_sellers, 5),
            'cr3_blocked': cr3_blocked,
            'monopoly_verdict': monopoly_verdict, 'monopoly_color': monopoly_color,
            'young_blood_share': young_blood_share,
            'young_blood_count': young_blood_count,
            'young_verdict': young_verdict,
            'demand_ok': demand_ok,
            'demand_total_reviews': total_reviews,
            'demand_est_sales': demand_est_sales,
            'logistics_high_risk_pct': lhrp, 'logistics_high_risk_count': high_risk,
            'median_price': med_price,
            'logistics_verdict': lv, 'logistics_is_critical': lic,
            'composite_verdict': composite_verdict,
            'products': [
                {'pos': p.position, 'title': p.title[:60], 'reviews': p.reviews,
                 'price': p.price, 'is_sponsored': p.is_sponsored,
                 'seller_name': p.seller_name, 'brand_name': p.brand_name}
                for p in self.products
            ],
        }
