import os
import sqlite3
import json
from datetime import datetime
from typing import Optional


DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "monitoring.db")


def _get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def init_db():
    conn = _get_conn()
    try:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS monitored_pages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                url TEXT NOT NULL UNIQUE,
                name TEXT NOT NULL DEFAULT '',
                page_type TEXT NOT NULL DEFAULT 'search',
                created_at TEXT NOT NULL DEFAULT (datetime('now')),
                last_scraped_at TEXT
            );

            CREATE TABLE IF NOT EXISTS product_snapshots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                page_id INTEGER NOT NULL REFERENCES monitored_pages(id) ON DELETE CASCADE,
                product_id TEXT NOT NULL,
                title TEXT NOT NULL DEFAULT '',
                price INTEGER,
                old_price INTEGER,
                reviews INTEGER NOT NULL DEFAULT 1,
                rating REAL,
                seller_name TEXT,
                brand_name TEXT,
                is_sponsored INTEGER NOT NULL DEFAULT 0,
                position INTEGER NOT NULL DEFAULT 0,
                scraped_at TEXT NOT NULL DEFAULT (datetime('now'))
            );

            CREATE INDEX IF NOT EXISTS idx_snapshots_page
                ON product_snapshots(page_id, scraped_at);
            CREATE INDEX IF NOT EXISTS idx_snapshots_product
                ON product_snapshots(page_id, product_id, scraped_at);
        """)
        conn.commit()
    finally:
        conn.close()


# -----------------------------------------------------------------------
# Pages
# -----------------------------------------------------------------------
def add_page(url: str, name: str = "", page_type: str = "search") -> int:
    conn = _get_conn()
    try:
        cur = conn.execute(
            "INSERT OR IGNORE INTO monitored_pages (url, name, page_type) VALUES (?, ?, ?)",
            (url, name or _name_from_url(url), page_type),
        )
        conn.commit()
        return cur.lastrowid or _get_page_id_by_url(conn, url)
    finally:
        conn.close()


def _get_page_id_by_url(conn, url: str) -> Optional[int]:
    row = conn.execute("SELECT id FROM monitored_pages WHERE url = ?", (url,)).fetchone()
    return row["id"] if row else None


def _name_from_url(url: str) -> str:
    import re
    return re.sub(r'https?://(www\.)?ozon\.ru/', '', url).replace('/', '_')[:30]


def get_all_pages() -> list[dict]:
    conn = _get_conn()
    try:
        rows = conn.execute(
            "SELECT id, url, name, page_type, created_at, last_scraped_at FROM monitored_pages ORDER BY id DESC"
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def delete_page(page_id: int):
    conn = _get_conn()
    try:
        conn.execute("DELETE FROM product_snapshots WHERE page_id = ?", (page_id,))
        conn.execute("DELETE FROM monitored_pages WHERE id = ?", (page_id,))
        conn.commit()
    finally:
        conn.close()


# -----------------------------------------------------------------------
# Snapshots
# -----------------------------------------------------------------------
def save_snapshot(page_id: int, products: list[dict]) -> str:
    """Save a snapshot of all products for a page. Returns the timestamp used."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = _get_conn()
    try:
        # Update last_scraped_at
        conn.execute(
            "UPDATE monitored_pages SET last_scraped_at = ?, name = ? WHERE id = ?",
            (ts, _products_to_name(products), page_id),
        )

        for pr in products:
            conn.execute(
                """INSERT INTO product_snapshots
                   (page_id, product_id, title, price, old_price, reviews, rating,
                    seller_name, brand_name, is_sponsored, position, scraped_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    page_id,
                    str(pr.get("id", pr.get("product_id", ""))),
                    pr.get("title", ""),
                    pr.get("price"),
                    pr.get("old_price"),
                    int(pr.get("reviews", 1)),
                    pr.get("rating"),
                    pr.get("seller_name"),
                    pr.get("brand_name"),
                    1 if pr.get("is_sponsored") else 0,
                    int(pr.get("position", 0)),
                    ts,
                ),
            )
        conn.commit()
        return ts
    finally:
        conn.close()


def _products_to_name(products: list[dict]) -> str:
    if not products:
        return ""
    return products[0].get("title", "")[:20]


def get_last_snapshot(page_id: int) -> list[dict]:
    """Get the most recent snapshot for a page."""
    conn = _get_conn()
    try:
        row = conn.execute(
            "SELECT scraped_at FROM product_snapshots WHERE page_id = ? ORDER BY scraped_at DESC LIMIT 1",
            (page_id,),
        ).fetchone()
        if not row:
            return []
        ts = row["scraped_at"]
        rows = conn.execute(
            "SELECT * FROM product_snapshots WHERE page_id = ? AND scraped_at = ? ORDER BY position",
            (page_id, ts),
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_snapshot_history(page_id: int, product_id: str) -> list[dict]:
    """Get all snapshots for a specific product across time."""
    conn = _get_conn()
    try:
        rows = conn.execute(
            """SELECT price, old_price, reviews, rating, position, scraped_at
               FROM product_snapshots
               WHERE page_id = ? AND product_id = ?
               ORDER BY scraped_at DESC""",
            (page_id, product_id),
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


# -----------------------------------------------------------------------
# Change detection
# -----------------------------------------------------------------------
def detect_changes(page_id: int, new_products: list[dict]) -> dict:
    """Compare new_products with the last snapshot.
    Returns:
        new_items: list of product_ids not in last snapshot
        changed_items: list of (product_id, changes_dict)
        unchanged_items: list of product_ids with no changes
    """
    last = get_last_snapshot(page_id)
    last_by_id = {p["product_id"]: p for p in last}
    new_by_id = {str(p.get("id", p.get("product_id", ""))): p for p in new_products}

    new_ids = set(new_by_id.keys()) - set(last_by_id.keys())
    common_ids = set(new_by_id.keys()) & set(last_by_id.keys())

    changed = []
    unchanged = []

    for pid in common_ids:
        old = last_by_id[pid]
        new = new_by_id[pid]
        diffs = {}
        for field in ("price", "old_price", "reviews", "rating"):
            old_val = old.get(field)
            new_val = new.get(field) if field in ("price", "old_price", "reviews") else new.get(field)
            # Normalize for comparison
            old_v = old_val if old_val is not None else 0
            new_v = new_val if new_val is not None else 0
            if field == "rating":
                old_v = round(old_v or 0, 2)
                new_v = round(new_v or 0, 2)
            if old_v != new_v:
                diffs[field] = {"old": old_val, "new": new_val}
        if diffs:
            changed.append((pid, diffs))
        else:
            unchanged.append(pid)

    return {
        "new_ids": list(new_ids),
        "changed": changed,
        "unchanged": unchanged,
        "new_count": len(new_ids),
        "changed_count": len(changed),
        "unchanged_count": len(unchanged),
    }


def get_page_name(page_id: int) -> str:
    conn = _get_conn()
    try:
        row = conn.execute("SELECT name, url FROM monitored_pages WHERE id = ?", (page_id,)).fetchone()
        return row["name"] + " (" + row["url"][:40] + ")" if row else "Неизвестно"
    finally:
        conn.close()
