"""Zero-dependency offline icon & logo search CLI (Chinese + English fuzzy matching).

Keeps Agent context lean: instead of loading the entire 187-item icons-index.json (~40 KB),
query by topic/keyword and get the top matching icon IDs in ~100 tokens.

Usage:
    python scripts/search_icons.py --query "导弹 卫星 雷达" --limit 10
    python scripts/search_icons.py --category tech-physics
    python scripts/search_icons.py --list-categories
"""

from __future__ import annotations

import argparse
import difflib
import json
from pathlib import Path
from typing import Any

ASSETS_DIR = Path(__file__).resolve().parent.parent / "assets"
INDEX_PATH = ASSETS_DIR / "icons-index.json"


def load_catalog() -> dict[str, Any]:
    return json.loads(INDEX_PATH.read_text(encoding="utf-8"))


def score_item(item: dict[str, Any], tokens: list[str]) -> float:
    hay_id = item["id"].lower()
    hay_name = item["name"].lower()
    hay_kw = item.get("keywords", "").lower()
    hay_all = f"{hay_id} {hay_name} {hay_kw}"
    total = 0.0
    for tok in tokens:
        t = tok.lower()
        if t == hay_id or t == hay_name:
            total += 10.0
        elif t in hay_id:
            total += 6.0
        elif t in hay_name:
            total += 5.5
        elif t in hay_kw:
            total += 4.0
        else:
            ratio = difflib.SequenceMatcher(None, t, hay_id).ratio()
            if ratio >= 0.62:
                total += ratio * 3.0
            elif any(ch in hay_all for ch in t if ord(ch) > 127):
                # Partial Chinese char overlap
                overlap = sum(1 for ch in t if ord(ch) > 127 and ch in hay_all)
                if overlap >= 2 or (len(t) == 1 and overlap == 1):
                    total += overlap * 1.2
    return total


def search_icons(query: str = "", category: str | None = None, limit: int = 10) -> list[dict[str, Any]]:
    catalog = load_catalog()
    items = catalog["items"]
    if category:
        items = [it for it in items if it["category"] == category]
    if not query.strip():
        return items[:limit]
    tokens = [tok for tok in query.replace(",", " ").replace("、", " ").split() if tok]
    scored = []
    for it in items:
        sc = score_item(it, tokens)
        if sc > 0:
            scored.append((sc, it))
    scored.sort(key=lambda pair: (-pair[0], pair[1]["id"]))
    return [it for _, it in scored[:limit]]


def suggest_similar_ids(bad_id: str, limit: int = 3) -> list[str]:
    catalog = load_catalog()
    all_ids = [it["id"] for it in catalog["items"]]
    matches = difflib.get_close_matches(bad_id, all_ids, n=limit, cutoff=0.45)
    if not matches:
        matches = [it["id"] for it in search_icons(bad_id, limit=limit)]
    return matches[:limit]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--query", "-q", default="", help="Chinese or English keywords (space-separated)")
    parser.add_argument("--category", "-c", default=None, help="Filter by category id (e.g. aerospace, tech-ai, logos)")
    parser.add_argument("--limit", "-n", type=int, default=10, help="Maximum results to return (default 10)")
    parser.add_argument("--list-categories", action="store_true", help="List all available categories and counts")
    parser.add_argument("--json", action="store_true", help="Output compact JSON")
    args = parser.parse_args()

    catalog = load_catalog()
    if args.list_categories:
        for cat in catalog["categories"]:
            cnt = sum(1 for it in catalog["items"] if it["category"] == cat["id"])
            print(f"{cat['id']:<14} {cat['label']} ({cnt})")
        return

    hits = search_icons(query=args.query, category=args.category, limit=args.limit)
    if args.json:
        print(json.dumps([{"id": h["id"], "name": h["name"], "category": h["category"], "file": h["file"]} for h in hits], ensure_ascii=False))
        return

    if not hits:
        print("No matching offline icons found.")
        return
    for h in hits:
        print(f"{h['id']:<20} | {h['name']:<14} | {h['category']:<12} | {h['file']}")


if __name__ == "__main__":
    main()
