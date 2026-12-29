"""Product weight rules: Shopify weight = net weight from the sheet specs, shipping weight goes in the description."""
import re

NUM = r"(\d+(?:[.,]\d+)?)"
UNIT_RE = r"\s*(kgs?|grams?|g|lbs?)\b"
UNIT = {"kg": 1000, "kgs": 1000, "g": 1, "gram": 1, "grams": 1, "lb": 453.592, "lbs": 453.592}
SHIP_RE = re.compile(r"\s*<p>\s*(Net|Shipping) weight:.*?</p>", re.I | re.S)


def _grams(n, unit):
    return round(float(n.replace(",", ".")) * UNIT[unit.lower()])


def _values(line):
    return [_grams(n, u) for n, u in re.findall(NUM + UNIT_RE, line, re.I)]


def _numbers(text):
    return set(re.findall(r"\d+(?:\.\d+)?", text or ""))


EACH_RE = re.compile(r"\b(each|per|single|one)\b", re.I)
COUNT_RE = re.compile(r"\bset of (\d+)\b|\b(\d+)\s*(?:pcs|pieces|pack|piece)\b|\b(\d+)-pack\b|\b(pair)\b", re.I)


def _set_count(title):
    m = COUNT_RE.search(title or "")
    if not m:
        return 1
    if m.group(4):
        return 2
    return int(next(g for g in m.groups()[:3] if g))


def net_weight(spec, sku="", title=""):
    """Net weight of the whole listing in grams, or None when it is missing or unclear.
    "Net weight of each chair: 6 kg" on a "Set of 4" title is 24 kg."""
    grams, line = _net_line(spec, sku, title)
    if grams and line and EACH_RE.search(line.split(":")[0]):
        grams *= _set_count(title)
    return grams


def _net_line(spec, sku, title):
    lines = [l.strip() for l in re.split(r"[\n;]", spec or "") if l.strip()]
    net = [l for l in lines if re.search(r"net\s*weight", l, re.I) and _values(l)]
    if not net:  # some suppliers write the product's own weight as item / product weight
        net = [l for l in lines if re.search(r"\b(item|product)\s*weight", l, re.I) and _values(l)]
    if not net:
        return None, None
    every = [v for l in net for v in _values(l)]
    if max(every) <= min(every) * 1.03:  # the same weight written twice, e.g. "3.31 lbs" and "1.5 kg"
        return every[-1], net[-1]
    for l in net:  # "Total Net Weight: 1.3 kg", "Net Weight of 3 PCS: 16 kg"
        if re.search(r"total|\b\d+\s*(pcs|pieces)\b", l.split(":")[0], re.I) and len(_values(l)) == 1:
            return _values(l)[0], l
    hints = _numbers(title) | _numbers(re.sub(r"^COW-\d+-|-New$", "", sku).split("-", 1)[-1])
    for l in net:  # "Net Weight(6 Pannels): 14 kg" for a 6 panel title, "(8-Panel)" for SKU ...-8
        label = l.split(":")[0]
        if re.search(r"net\s*weight", label, re.I) and _numbers(label) & hints and len(_values(l)) == 1:
            return _values(l)[0], l
    return None, None


def kg_text(kg):
    return f"{round(float(kg), 1):g}"


def net_text(spec, sku="", title=""):
    """'24 kg (4 x 6 kg each)' for a set weighed per piece, '6 kg' otherwise, '' when unclear."""
    grams, line = _net_line(spec, sku, title)
    if not grams:
        return ""
    n = _set_count(title) if line and EACH_RE.search(line.split(":")[0]) else 1
    if n > 1:
        return f"{kg_text(grams * n / 1000)} kg ({n} x {kg_text(grams / 1000)} kg each)"
    return f"{kg_text(grams / 1000)} kg"


def with_shipping(desc, sheet_kg, net=""):
    """Description with one closing weight paragraph: net weight (specs) and shipping weight (sheet kg)."""
    desc = SHIP_RE.sub("", desc or "").rstrip()
    parts = []
    if net:
        parts.append(f"Net weight: approx. {net}.")
    if sheet_kg not in (None, "") and float(sheet_kg):
        parts.append(f"Shipping weight: approx. {kg_text(sheet_kg)} kg including packaging.")
    if not parts:
        return desc
    return f"{desc}\n<p>{' '.join(parts)}</p>"


def sheet_kg(value):
    try:
        return float(re.sub(r"[^\d.]", "", str(value))) if value not in (None, "") else None
    except ValueError:
        return None
