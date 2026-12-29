"""One official Shopify color (the shopify.color-pattern values) for the Color column."""
import re
from pathlib import Path

_NO_COLOR_FILE = Path(__file__).with_name("no_color_categories.txt")
NO_COLOR = ({l.strip() for l in _NO_COLOR_FILE.read_text(encoding="utf-8").splitlines()
             if l.strip() and not l.startswith("#")} if _NO_COLOR_FILE.is_file() else set())

OFFICIAL = ["Beige", "Black", "Blue", "Bronze", "Brown", "Clear", "Gold", "Gray", "Green", "Multicolor", "Navy",
            "Orange", "Pink", "Purple", "Red", "Rose gold", "Silver", "White", "Yellow"]
ALLOWED = [c for c in OFFICIAL if c != "Multicolor"]
_BY_LOWER = {c.lower(): c for c in OFFICIAL}

SYNONYMS = {
    "grey": "Gray", "charcoal": "Gray", "graphite": "Gray", "slate": "Gray", "ash": "Gray", "smoke": "Gray",
    "chrome": "Silver", "stainless": "Silver", "steel": "Silver", "metal": "Silver", "aluminium": "Silver",
    "aluminum": "Silver", "cream": "Beige", "ivory": "Beige", "khaki": "Beige", "tan": "Beige", "sand": "Beige",
    "taupe": "Beige", "linen": "Beige", "off-white": "White", "offwhite": "White", "champagne": "Gold",
    "golden": "Gold", "brass": "Gold", "copper": "Bronze", "coffee": "Brown", "espresso": "Brown",
    "walnut": "Brown", "oak": "Brown", "teak": "Brown", "chocolate": "Brown", "mahogany": "Brown",
    "cherry": "Brown", "wood": "Brown", "wooden": "Brown", "cognac": "Brown", "caramel": "Brown",
    "camel": "Brown", "navy blue": "Navy", "teal": "Blue", "turquoise": "Blue", "aqua": "Blue", "cyan": "Blue",
    "burgundy": "Red", "wine": "Red", "maroon": "Red", "rose": "Pink", "blush": "Pink", "violet": "Purple",
    "lavender": "Purple", "lilac": "Purple", "mint": "Green", "olive": "Green", "sage": "Green",
    "emerald": "Green", "transparent": "Clear", "rose-gold": "Rose gold",
}
SHADES = re.compile(r"\b(light|dark|deep|sky|pale|bright|matte|matt|glossy|rustic|vintage|antique|distressed|"
                    r"metallic|warm|cool|soft|pastel|baby|hot|royal|jet|pure|snow|solid)\b", re.I)
SPLIT = re.compile(r"\s*(?:/|,|;|&|\+|\||\band\b|\bwith\b)\s*", re.I)
WORD = re.compile(r"\b(" + "|".join(sorted(map(re.escape, list(_BY_LOWER) + list(SYNONYMS)), key=len, reverse=True))
                  + r")\b", re.I)


def _one(part):
    """Official color for one color name such as 'Dark Grey', else None."""
    p = SHADES.sub(" ", part.lower()).strip()
    p = re.sub(r"\s+", " ", p)
    if p in _BY_LOWER:
        return _BY_LOWER[p]
    if p in SYNONYMS:
        return SYNONYMS[p]
    return None


def pick(value):
    """One official color (never Multicolor) for Claude's Color value, else None.
    'Grey/White' gives Gray: the first color is the main one."""
    value = (value or "").strip()
    if not value:
        return None
    for part in SPLIT.split(value):
        if not part:
            continue
        one = _one(part)
        if one == "Multicolor" or (one is None and re.search(r"multi|natural|assorted|mixed|various", part, re.I)):
            return None
        if one:
            return one
        return None
    return None


def allowed_for(category):
    """False when the Shopify category has no Color attribute: Shopify rejects a color-pattern value there."""
    return (category or "").strip() not in NO_COLOR


def from_text(text):
    """First official color named in a title or description, else None."""
    for m in WORD.finditer(text or ""):
        one = _one(m.group(1))
        if one and one != "Multicolor":
            return one
    return None
