"""Product Type in the singular: 'Plant Stands' -> 'Plant Stand', 'Storage Benches' -> 'Storage Bench'."""
import re

# words that already are singular, or have no singular form for a product type
KEEP = {"christmas", "kids", "glass", "chess", "dress", "mattress", "fitness", "tennis", "canvas", "atlas",
        "series", "species", "scissors", "pants", "shorts", "jeans", "trousers", "leggings", "goggles",
        "binoculars", "tongs", "pliers", "clothes", "supplies", "accessories", "arts", "crafts", "sports",
        "games", "toys", "news", "headphones", "earphones", "sunglasses", "glasses", "overalls", "pyjamas",
        "pajamas", "boots", "shoes", "socks", "slippers", "sandals", "skis", "gloves", "mittens", "drawers",
        "bus", "cactus", "lotus", "walrus", "octopus", "abacus", "status", "bonus", "campus", "corpus",
        "hippopotamus", "plus", "gas", "bias", "oasis", "basis", "axis", "chassis", "analysis", "lens",
        "bellows", "gallows", "stairs", "outdoors", "tropics", "electronics", "physics", "mathematics"}
IRREGULAR = {"shelves": "shelf", "knives": "knife", "leaves": "leaf", "halves": "half", "wolves": "wolf",
             "calves": "calf", "loaves": "loaf", "scarves": "scarf", "wives": "wife", "lives": "life",
             "children": "child", "people": "person", "men": "man", "women": "woman", "feet": "foot",
             "teeth": "tooth", "geese": "goose", "mice": "mouse", "dice": "die", "boxes": "box",
             "foxes": "fox", "toys": "toy", "keys": "key", "trays": "tray", "displays": "display",
             "days": "day", "ways": "way", "boys": "boy", "covers": "cover", "games": "game",
             "accessories": "accessory", "sets": "set", "shoes": "shoe", "boots": "boot", "slippers": "slipper",
             "sandals": "sandal", "socks": "sock", "gloves": "glove", "goggles": "goggle", "sports": "sport"}
# product-type phrases where the plural is the name (a pair or a group): leave them as they are
KEEP_PHRASE = re.compile(r"\b(bed sheets|curtains|blinds|drapes|lights|string lights|fairy lights|"
                         r"weights|dumbbells|stairs|steps|monkey bars|parallel bars|pull up bars|jeans|glasses|"
                         r"scissors|pliers|tongs|clothes|supplies|accessories|electronics|outdoors)$", re.I)


def _single(word):
    low = word.lower()
    suffix = next((k for k in ("shelves", "knives", "leaves", "halves", "loaves", "scarves", "boxes")
                   if low.endswith(k) and low != k), None)
    if low in IRREGULAR:
        out = IRREGULAR[low]
    elif suffix:  # Bookshelves -> Bookshelf, Toolboxes -> Toolbox
        out = low[: -len(suffix)] + IRREGULAR[suffix]
    elif low in KEEP or len(low) <= 3 or not low.endswith("s") or low.endswith(("ss", "us", "is", "'s")):
        return word
    elif low.endswith("ies") and len(low) > 4:
        out = low[:-3] + "y"
    elif low.endswith(("ches", "shes", "sses", "xes", "zzes")):
        out = low[:-2]
    elif low.endswith("oes") and low not in ("shoes", "canoes"):
        out = low[:-2]
    else:
        out = low[:-1]
    if word.isupper():
        return out.upper()
    if word[0].isupper():
        return out[0].upper() + out[1:]
    return out


def singular(ptype):
    """Last word of the product type in the singular. 'Kids Table Sets' -> 'Kids Table Set'."""
    t = (ptype or "").strip()
    if not t or KEEP_PHRASE.search(t):
        return t
    m = re.match(r"^(.*?)([A-Za-z']+)(\W*)$", t)
    if not m:
        return t
    head, last, tail = m.groups()
    return head + _single(last) + tail
