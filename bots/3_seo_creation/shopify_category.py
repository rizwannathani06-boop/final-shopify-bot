"""Category checks: Shopify 'Product category' (shopify_taxonomy.txt) and Google product category (google_taxonomy.txt)."""
from pathlib import Path

HERE = Path(__file__).parent


def _load(name, shopify_format):
    path = HERE / name
    if not path.exists():
        return set()
    lines = [l.strip() for l in open(path, encoding="utf-8") if l.strip() and not l.startswith("#")]
    return {l.split(" : ", 1)[1].strip() for l in lines if " : " in l} if shopify_format else set(lines)


SHOPIFY = _load("shopify_taxonomy.txt", True)
GOOGLE = _load("google_taxonomy.txt", False)


def _norm(s):
    return s.replace("\u2019", "'").strip().lower()


_INDEX = {id(SHOPIFY): {_norm(t): t for t in SHOPIFY}, id(GOOGLE): {_norm(t): t for t in GOOGLE}}


def children(value, names=SHOPIFY):
    """Direct sub-categories of value in the official list (empty for a final category)."""
    prefix = (value or "").strip() + " > "
    depth = prefix.count(" > ")
    return sorted(t for t in names if t.startswith(prefix) and t.count(" > ") == depth)


def nearest(value, names=SHOPIFY, min_levels=3):
    """The listed category for value: exact, or after fixing apostrophes / dropping invented deeper levels.
    None when that leaves fewer than min_levels levels (too vague to use)."""
    index = _INDEX[id(names)]
    parts = (value or "").replace("\u2019", "'").strip().split(" > ")
    while parts and len(parts) >= min_levels:
        hit = index.get(_norm(" > ".join(parts)))
        if hit:
            return hit
        parts.pop()
    return index.get(_norm(value or ""))
