import os
import time
import re
import random
import json as json_module
from typing import Optional, Callable
from urllib.parse import quote


# ---------------------------------------------------------------------------
# Human-like behavior helpers
# ---------------------------------------------------------------------------
def _human_delay_ms(min_ms: int = 300, max_ms: int = 2000) -> int:
    return random.randint(min_ms, max_ms)


def _simulate_mouse_movement(page, x1: int = 100, y1: int = 200,
                              x2: int = 800, y2: int = 400, steps: int = 0):
    """Move the mouse along a curved (bezier-like) path."""
    if steps <= 0:
        steps = random.randint(15, 35)
    cp_x = random.randint(min(x1, x2), max(x1, x2))
    cp_y = random.randint(min(y1, y2) - 60, max(y1, y2) + 60)
    for i in range(steps + 1):
        t = i / steps
        cx = (1 - t) ** 2 * x1 + 2 * (1 - t) * t * cp_x + t ** 2 * x2
        cy = (1 - t) ** 2 * y1 + 2 * (1 - t) * t * cp_y + t ** 2 * y2
        page.mouse.move(cx, cy)
        time.sleep(random.uniform(0.005, 0.025))


def _human_scroll(page, target_y: int):
    """Smooth scroll with ease-in-out."""
    current = page.evaluate("window.scrollY")
    steps = random.randint(8, 18)
    for i in range(1, steps + 1):
        t = i / steps
        eased = t ** 3 if t < 0.5 else 1 - (2 - 2 * t) ** 3 / 2
        next_y = current + (target_y - current) * eased
        page.evaluate(f"window.scrollTo(0, {int(next_y)})")
        time.sleep(random.uniform(0.03, 0.12))


def _move_mouse_to_random_element(page):
    """Hover mouse over a random link/image/button."""
    try:
        elements = page.query_selector_all('a[href], img, button, span')
        if not elements:
            return
        el = random.choice(elements[: min(len(elements), 50)])
        box = el.bounding_box()
        if box:
            x = box["x"] + box["width"] * random.uniform(0.2, 0.8)
            y = box["y"] + box["height"] * random.uniform(0.2, 0.8)
            page.mouse.move(x, y)
    except Exception:
        pass


def _patch_stealth(page):
    """Inject stealth evasions."""
    page.evaluate("""
        Object.defineProperty(navigator, 'webdriver', { get: () => false });
        window.chrome = { runtime: {} };
        Object.defineProperty(navigator, 'plugins', {
            get: () => [
                { name: 'Chrome PDF Plugin', filename: 'internal-pdf-viewer' },
                { name: 'Chrome PDF Viewer',
                  filename: 'mhjfbmdgcfjbbpaeojofohoefgiehjai' },
                { name: 'Native Client', filename: 'internal-nacl-plugin' },
            ]
        });
        Object.defineProperty(navigator, 'hardwareConcurrency', { get: () => 8 });
        Object.defineProperty(navigator, 'deviceMemory', { get: () => 8 });
    """)


# ---------------------------------------------------------------------------
# DOM-level data extraction (all visible products)
# ---------------------------------------------------------------------------
def _extract_products_from_dom(page) -> list[dict]:
    """Use JS to extract product data from the fully-rendered DOM.
    This captures ALL product cards, not just first-page tileGrid data."""

    raw = page.evaluate("""
        () => {
            const items = [];
            const seen = new Set();

            // Helper: get the outer text context for a product card
            function getCardText(link) {
                // Walk up from the link until we find an element that
                // contains both the title AND a price/review pattern
                let el = link.parentElement;
                const initialText = (link.textContent || '').trim();
                const hasPriceOrReview = (txt) =>
                    /[\\u20BD]/.test(txt) || /\\d+\\s*\\u043E\\u0442\\u0437\\u044B\\u0432/.test(txt);

                for (let i = 0; i < 15; i++) {
                    if (!el) break;
                    const txt = (el.textContent || '').trim();
                    // If this element is shared by many products, stop
                    if (hasPriceOrReview(txt) && txt.includes(initialText.substring(0, 20))) {
                        return [el, txt];
                    }
                    // Also check if el is likely the tile root
                    const cn = (el.className || '');
                    if (/widget-search-result|tile-root|grid-root|tsBody/.test(cn)) {
                        return [el, txt];
                    }
                    el = el.parentElement;
                }
                // Fallback: 7 levels up from link
                el = link.parentElement;
                for (let i = 0; i < 7; i++) {
                    if (!el) break;
                    el = el.parentElement;
                }
                return [el, (el ? el.textContent || '' : initialText).trim()];
            }

            // Find all product cards by the link pattern
            const links = document.querySelectorAll('a[href*="/product/"]');
            links.forEach(link => {
                const href = link.getAttribute('href') || '';
                const idMatch = href.match(/\\/product\\/[\\w-]+-(\\d+)\\/?/);
                const id = idMatch ? idMatch[1]
                       : href.match(/\\/product\\/(\\d+)\\/?/) ? href.match(/\\/product\\/(\\d+)\\/?/)[1]
                       : '';

                if (!id || seen.has(id)) return;
                seen.add(id);

                const [card, text] = getCardText(link);
                const html = card ? card.innerHTML || '' : '';

                // --- Price ---
                let price = null;
                let oldPrice = null;
                const rubMatches = [];
                const rubRe = /([\\d\\s]+)\\s*[\\u20BD]/g;
                let rm;
                while ((rm = rubRe.exec(text)) !== null) {
                    let val = rm[1].replace(/[\\s\\u2009\\u202F\\u00A0]/g, '');
                    let num = parseInt(val, 10);
                    if (num > 0) rubMatches.push(num);
                }
                if (rubMatches.length >= 2) {
                    price = rubMatches[0];
                    oldPrice = rubMatches[1];
                } else if (rubMatches.length === 1) {
                    price = rubMatches[0];
                }

                // --- Reviews ---
                let reviews = 1;
                const revMatch = text.match(/(\\d+)\\s*\\u043E\\u0442\\u0437\\u044B\\u0432/);
                if (revMatch) {
                    reviews = parseInt(revMatch[1], 10);
                }

                // --- Rating ---
                let rating = null;
                const ratMatch = text.match(/(\\d[.,]\\d)\\s*[\\u2605]/);
                if (ratMatch) {
                    rating = parseFloat(ratMatch[1].replace(',', '.'));
                } else {
                    const rat2 = text.match(/(\\d[.,]\\d)/);
                    if (rat2) {
                        let val = parseFloat(rat2[1].replace(',', '.'));
                        if (val >= 1 && val <= 5) rating = val;
                    }
                }

                // --- Title ---
                const spans = link.querySelectorAll('span');
                let title = '';
                for (const s of spans) {
                    const t = s.textContent.trim();
                    if (t.length > title.length && t.length >= 10) title = t;
                }
                if (!title) {
                    title = link.textContent.trim().substring(0, 200);
                }

                // --- Sponsored / Ad detection ---
                let isAd = false;
                if (/\\u0440\\u0435\\u043A\\u043B\\u0430\\u043C\\u0430|\\u0441\\u043F\\u043E\\u043D\\u0441\\u043E\\u0440|\\u043F\\u0440\\u043E\\u0434\\u0432\\u0438\\u0436\\u0435\\u043D\\u0438\\u0435/gi.test(text)) {
                    isAd = true;
                }
                if (/erid\\s*[=:]\\s*[A-Za-z0-9]+/i.test(text) || /erid/i.test(html)) {
                    isAd = true;
                }
                if (/data-widget\\s*=\\s*["']advert|class\\s*=\\s*["'][^"']*advert|class\\s*=\\s*["'][^"']*banner-adv/i.test(html)) {
                    isAd = true;
                }
                if (/\\u0442\\u0440\\u0430\\u0444\\u0430\\u0440\\u0435\\u0442|\\u043F\\u0440\\u043E\\u0434\\u0432\\u0438\\u0436\\u0435\\u043D\\u0438\\u0435\\s+\\u0432\\s+\\u043F\\u043E\\u0438\\u0441\\u043A\\u0435|trafaret/gi.test(text)) {
                    isAd = true;
                }
                if (/linear-gradient.*#F1117E.*#F1117E/i.test(html)) {
                    isAd = true;
                }

                if (title.length >= 10) {
                    items.push({
                        id: id,
                        title: title.substring(0, 200),
                        price: price,
                        old_price: oldPrice,
                        reviews: reviews,
                        rating: rating,
                        is_sponsored: isAd,
                    });
                }
            });
            return items;
        }
    """)
    return raw


# ---------------------------------------------------------------------------
# Main scrape function
# ---------------------------------------------------------------------------
def scrape_ozon_page(
    url: str,
    output_dir: str = "",
    max_scrolls: int = 60,
    scroll_delay: float = 1.5,
    headless: bool = False,
    progress_callback: Optional[Callable] = None,
) -> tuple[str, str]:
    """
    Open an Ozon URL in a real Chromium browser with stealth evasions,
    scroll to load all product tiles, extract DOM product data as JSON,
    and save rendered HTML.

    Returns (html_filepath, json_filepath).
    """

    if not re.match(r'https?://(www\.)?ozon\.ru/', url):
        raise ValueError("URL должен указывать на ozon.ru")

    try:
        from playwright_stealth import stealth_sync
        _HAS_STEALTH = True
    except ImportError:
        _HAS_STEALTH = False

    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

    pw = sync_playwright().start()
    browser = None
    try:
        browser = pw.chromium.launch(
            headless=headless,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
                "--disable-dev-shm-usage",
            ],
        )
        context = browser.new_context(
            viewport={"width": 1366, "height": 768},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/126.0.0.0 Safari/537.36"
            ),
            locale="ru-RU",
            timezone_id="Europe/Moscow",
            screen={"width": 1366, "height": 768},
            device_scale_factor=1,
            is_mobile=False,
            has_touch=False,
        )
        page = context.new_page()
        page.set_default_timeout(30000)

        if _HAS_STEALTH:
            stealth_sync(page)
        _patch_stealth(page)

        if progress_callback:
            progress_callback("state", "Открываю страницу...")

        page.goto(url, wait_until="domcontentloaded", timeout=45000)
        page.wait_for_timeout(random.randint(3000, 5000))

        # Human mouse movement
        vw, vh = 1366, 768
        for _ in range(random.randint(2, 4)):
            _simulate_mouse_movement(
                page,
                x1=random.randint(100, vw - 200),
                y1=random.randint(100, vh - 200),
                x2=random.randint(100, vw - 200),
                y2=random.randint(100, vh - 200),
            )
            page.wait_for_timeout(random.randint(200, 600))

        try:
            page.wait_for_selector("body", timeout=10000)
        except PWTimeout:
            pass

        body_text = page.locator("body").inner_text(timeout=5000)
        if "enable JavaScript" in body_text or "javascript" in body_text.lower():
            raise RuntimeError(
                "Ozon заблокировал запрос (анти-бот). "
                "Попробуйте запустить в видимом режиме (headless=False) "
                "или откройте страницу вручную в браузере и сохраните HTML."
            )

        try:
            page.wait_for_selector('a[href*="/product/"]', timeout=15000)
        except PWTimeout:
            pass

        page.wait_for_timeout(random.randint(2000, 3000))
        _move_mouse_to_random_element(page)
        page.wait_for_timeout(random.randint(600, 1200))

        # ---- Scroll loop: aggressive bottom-scroll ----
        last_count = 0
        stall_streak = 0
        scroll_cycles = 0
        for n in range(max_scrolls):
            count = len(page.query_selector_all('a[href*="/product/"]'))
            if progress_callback:
                progress_callback(
                    "progress",
                    f"Прокрутка {n + 1}/{max_scrolls} — товаров в DOM: {count}",
                )

            # === All the way to the bottom, not incremental ===
            body_height = page.evaluate("document.body.scrollHeight")
            _human_scroll(page, body_height)
            page.wait_for_timeout(random.randint(1200, 2000))

            # Wait for loading spinner to disappear
            try:
                page.wait_for_selector(
                    'div[class*="loader"], div[class*="spinner"], div[class*="preloader"]',
                    state="hidden", timeout=3000,
                )
            except Exception:
                pass

            page.wait_for_timeout(random.randint(500, 1200))

            # Sometimes scroll down a bit more to trigger lazy load
            _human_scroll(page, body_height + 200)
            page.wait_for_timeout(800)

            # Hover a random element
            if random.random() < 0.3:
                _move_mouse_to_random_element(page)

            new_count = len(page.query_selector_all('a[href*="/product/"]'))

            if new_count == last_count:
                stall_streak += 1
            else:
                stall_streak = 0
                scroll_cycles += 1

            # Stop after enough stall cycles
            if stall_streak >= 4 and n >= 8:
                break
            last_count = new_count

        # ---- Final sweep: scroll up, then back down to force re-render ----
        if progress_callback:
            progress_callback("state", "Финальная прокрутка для дозагрузки...")

        # Scroll up a bit, wait, then back to bottom (triggers lazy-load)
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(1000)
        for _ in range(3):
            _human_scroll(page, page.evaluate("document.body.scrollHeight"))
            page.wait_for_timeout(1000)

        # Final count
        final_count = len(page.query_selector_all('a[href*="/product/"]'))
        if progress_callback:
            progress_callback("state", f"Загружено товаров: {final_count}")

        # ---- Extract product data from DOM ----
        if progress_callback:
            progress_callback("state", "Извлекаю данные товаров из DOM...")
        dom_data = _extract_products_from_dom(page)

        # ---- Save HTML ----
        if progress_callback:
            progress_callback("state", "Сохраняю HTML...")
        rendered = page.content()

        url_part = re.sub(r'https?://(www\.)?ozon\.ru/', '', url)
        safe = re.sub(r'[^a-zA-Zа-яА-ЯёЁ0-9\-_]', '_', url_part)[:50]
        if not output_dir:
            output_dir = os.path.dirname(os.path.abspath(__file__))

        html_path = os.path.join(output_dir, f"ozon_{safe}.html")
        html_path = re.sub(r'_+', '_', html_path)
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(rendered)

        # ---- Save JSON ----
        json_path = html_path.replace(".html", "_data.json")
        with open(json_path, "w", encoding="utf-8") as f:
            json_module.dump(dom_data, f, ensure_ascii=False, indent=2)

        if progress_callback:
            progress_callback("state", f"Готово: {len(dom_data)} товаров")

        return html_path, json_path

    finally:
        if browser:
            browser.close()
        try:
            pw.stop()
        except Exception:
            pass


def scrape_search_query(
    query: str,
    output_dir: str = "",
    max_items: int = 120,
    headless: bool = False,
    progress_callback: Optional[Callable] = None,
) -> tuple[str, str]:
    """Search Ozon by keyword and scrape the results page."""
    search_url = (
        f"https://www.ozon.ru/search/?text={quote(query)}&from_global=true"
    )
    # Ozon loads ~36 items per "page" in infinite scroll
    # To get 100+ items reliably, scroll at least ceil(max_items / 30) + 5 buffer
    pages_needed = max(5, (max_items // 25) + 5)
    return scrape_ozon_page(
        search_url,
        output_dir=output_dir,
        max_scrolls=pages_needed,
        scroll_delay=2.0,
        headless=headless,
        progress_callback=progress_callback,
    )
