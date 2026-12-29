"""Audit of one product result from Local SEO (Claude Code), before it is saved.

audit(data, sheet, image_names) -> (hard, soft)
  hard: rule breaks that must be fixed (a product is never saved with these)
  soft: SEO / GEO polish points; asked for again, but after the last try the product is saved with them noted

Checks: exact Shopify and Google taxonomy lines, fixed column values, lengths and formats from the store rules,
facts and numbers against the sheet, brand names, images and alt texts, own wording and AI-search (GEO) points.
"""
import re
from pathlib import Path

import color

ROOT = Path(__file__).resolve().parents[2]
TAXONOMY_DIR = ROOT / "Claude Project Files"
BRAND_RE = re.compile(r"\b(costway|gymax|goplus|honey ?joy|babyjoy|tangkula|topbuy|giantex)\b", re.I)
ALLOWED_TAGS = {"p", "strong", "ul", "li", "br", "b", "em"}
COPY_WORDS = 8
FACT_WORDS = {"cm", "mm", "kg", "g", "lbs", "x", "l", "w", "h", "and", "with", "the", "for", "of", "in", "a"}

FIXED = {  # column -> exact value from the store rules
    4: "Pretty and Practical", 8: "TRUE", 9: "draft", 12: "Title", 13: "Default Title", 24: "TRUE",
    30: "shopify", 32: "DENY", 34: "kg", 35: "TRUE", 36: "manual", 38: "1", 41: "FALSE", 51: "new", 52: "TRUE",
}
MUST_BE_EMPTY = [11, 14, 15, 16, 17, 18, 19, 20, 25, 26, 27, 28, 29, 37, 40, 48, 54, 55, 56, 57]


def _lines(name):
    path = TAXONOMY_DIR / name
    if not path.is_file():
        return set()
    return {l.strip() for l in path.read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#")}


SHOPIFY = _lines("shopify_categories.txt")
GOOGLE = _lines("google_categories.txt")


def _text(html):
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", str(html or ""))).strip()


def _words(text):
    return re.findall(r"[a-z0-9]+(?:'[a-z]+)?", _text(text).lower())


def copied_phrases(text, sheet_text):
    """Sentences (COPY_WORDS+ words, mostly words not numbers) copied word for word from the sheet."""
    source = _words(sheet_text)
    grams = {tuple(source[i:i + COPY_WORDS]) for i in range(len(source) - COPY_WORDS + 1)}
    words = _words(text)
    spans, start, end = [], None, -1
    for i in range(len(words) - COPY_WORDS + 1):
        if tuple(words[i:i + COPY_WORDS]) in grams:
            if start is None or i > end:
                if start is not None:
                    spans.append(" ".join(words[start:end]))
                start = i
            end = i + COPY_WORDS
    if start is not None:
        spans.append(" ".join(words[start:end]))
    prose = lambda s: sum(1 for w in s.split() if w.isalpha() and w not in FACT_WORDS) >= 6
    return [s for s in dict.fromkeys(spans) if prose(s)]


def _numbers(text):
    """Numbers that carry a fact (sizes, weights, counts with a unit), normalised: 31.50 -> 31.5."""
    out = set()
    for n in re.findall(r"(?<![\w.])(\d+(?:[.,]\d+)?)\s*(?:cm|mm|m|kg|g|l|ml|litres?|liters?|w|v|d|lbs?|\"|in|inch|"
                        r"inches|pcs|pieces|x)\b", str(text or ""), re.I):
        n = n.replace(",", ".")
        out.add(n.rstrip("0").rstrip(".") if "." in n else n)
    return out


def _sheet_numbers(sheet_text):
    nums = set()
    for n in re.findall(r"\d+(?:[.,]\d+)?", sheet_text):
        n = n.replace(",", ".")
        nums.add(n.rstrip("0").rstrip(".") if "." in n else n)
        try:  # inches and lbs in the sheet may be converted to cm and kg
            v = float(n)
            for k in (2.54, 0.453592, 0.0254 * 100, 1000, 0.001, 10, 0.1):
                c = round(v * k, 1)
                nums.add(str(int(c)) if c.is_integer() else str(c))
                nums.add(str(round(v * k)))
        except ValueError:
            pass
    return nums


def main_keyword(title):
    """The first 3 words of the title, stopping before a number word: "Room Divider 6-Panel ..." -> "room divider"
    (a "6" from "6-panel" or "3-in-1" is not part of the keyword shoppers type)."""
    out = []
    for w in _words(title):
        if re.search(r"\d", w) or len(out) == 3:
            break
        out.append(w)
    return " ".join(out) if len(out) >= 2 else " ".join(_words(title)[:3])


def audit(data, sheet, image_names, sku):
    cols = data.get("columns") or {}
    if isinstance(cols, list):
        cols = {str(k): v for k, v in enumerate(cols, 1)}
    c = lambda n: str(cols.get(str(n), "") or "").strip()
    sheet_text = " ".join(str(v) for v in sheet.values())
    desc, bullets, faq, specs = (str(data.get(k) or "") for k in ("description", "bullets", "faq", "specifications"))
    hard, soft = [], []

    # ---- categories: one exact line of the taxonomy files
    if c(5) not in SHOPIFY:
        hard.append(f'col 5 Product category "{c(5)}" is not one exact line of shopify_categories.txt')
    if c(45) not in GOOGLE:
        hard.append(f'col 45 Google product category "{c(45)}" is not one exact line of google_categories.txt')

    # ---- fixed values and empty columns
    for n, want in FIXED.items():
        if c(n) != want:
            hard.append(f'col {n} must be "{want}" (got "{c(n)}")')
    for n in MUST_BE_EMPTY:
        if c(n):
            hard.append(f"col {n} must be empty (got \"{c(n)[:40]}\")")
    for n in (1, 2, 6, 7, 39, 42, 43, 44, 49, 50, 53):
        if not c(n):
            hard.append(f"col {n} is empty and must have a value")

    # ---- title, handle, type, tags, SEO fields
    title = c(1)
    if title and not 60 <= len(title) <= 65:
        hard.append(f"col 1 Title must be 60 to 65 characters (it is {len(title)})")
    if "|" in title:
        hard.append('col 1 Title must not contain "|"')
    handle = c(2)
    if handle and not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", handle):
        hard.append(f'col 2 URL handle "{handle}" must be lowercase words joined with "-"')
    if handle and sku.lower() in handle:
        hard.append("col 2 URL handle must not contain the SKU")
    if handle and len(handle.split("-")) > 6:
        soft.append(f'col 2 URL handle "{handle}" is too long: use 3 to 6 words, main keyword first')
    if c(6) and not 1 <= len(c(6).split()) <= 3:
        hard.append(f'col 6 Type "{c(6)}" must be 1 to 3 words')
    tags = [t for t in c(7).split(",") if t]
    if tags and not 8 <= len(tags) <= 12:
        hard.append(f"col 7 Tags must be 8 to 12 tags (got {len(tags)})")
    if any(not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", t) for t in tags) or " " in c(7):
        hard.append("col 7 Tags must be lowercase, words joined with \"-\", separated by commas without spaces")
    if c(10) != sku:
        hard.append(f"col 10 SKU must be exactly {sku}")
    if c(42) and not 50 <= len(c(42)) <= 60:
        hard.append(f"col 42 SEO title must be 50 to 60 characters (it is {len(c(42))})")
    if c(43) and not 140 <= len(c(43)) <= 155:
        hard.append(f"col 43 SEO description must be 140 to 155 characters (it is {len(c(43))})")
    if c(44) and color.pick(c(44)) is None:
        hard.append(f'col 44 Color "{c(44)}" is not one colour name from shopify_colors.txt')
    if c(46) not in ("", "Unisex"):
        hard.append('col 46 Gender must be "Unisex" or empty')
    if c(47) not in ("", "Kids", "Adult"):
        hard.append('col 47 Age group must be "Kids", "Adult" or empty')
    if c(53) and not re.fullmatch(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+){1,3}", c(53)):
        hard.append(f'col 53 Custom label 0 "{c(53)}" must be 2 to 4 words joined with "-"')
    packed = [c(58), c(59), c(60)]
    if any(packed):
        if not all(re.fullmatch(r"\d+(?:\.\d+)?", p) for p in packed) or c(61) != "cm":
            hard.append("cols 58 to 61 packed size must be three numbers with unit cm, or all empty")
    elif c(61):
        hard.append("col 61 must be empty when 58 to 60 are empty")

    # ---- facts must come from the sheet
    if c(31) and c(31) not in re.findall(r"\d+", " ".join(str(sheet.get(k, "")) for k in ("QTY", "Qty", "Quantity"))):
        hard.append(f"col 31 Inventory quantity {c(31)} is not the QTY of the sheet")
    allowed = _sheet_numbers(sheet_text)
    unknown = sorted(n for n in _numbers(" ".join([_text(desc), bullets, faq, specs, title, c(43)])) if n not in allowed)
    if unknown:
        soft.append(f"these numbers are not in the sheet: {', '.join(unknown[:8])}. Keep one only if an image "
                    f"clearly shows it, otherwise remove it")
    brand = BRAND_RE.search(" ".join([title, handle, c(7), c(42), c(43), c(39), _text(desc), bullets, faq]
                                     + [str(i.get("new", "")) + " " + str(i.get("alt", "")) for i in data.get("images") or []]))
    if brand:
        hard.append(f'the brand name "{brand.group(0)}" is used; never write brand names other than Pretty and Practical')

    # ---- description
    plain = _text(desc)
    count = len(plain.split())
    if not 150 <= count <= 250:
        hard.append(f"description must be 150 to 250 words (it has {count})")
    if len(re.findall(r"<p>", desc)) < 3:
        hard.append("description must have 3 paragraphs in <p> tags")
    bad_tags = {t.lower() for t in re.findall(r"</?\s*([a-z0-9]+)", desc, re.I)} - ALLOWED_TAGS
    if bad_tags:
        hard.append(f"description may only use <p>, <strong>, <ul>, <li>, <br> (found {', '.join(sorted(bad_tags))})")
    if re.search(r"shipping weight", plain, re.I):
        hard.append("description must not mention the shipping weight (the bot adds it)")

    # ---- bullets, FAQ, specifications
    blines = [l for l in bullets.splitlines() if l.strip()]
    if not 5 <= len(blines) <= 6:
        hard.append(f"bullets must be 5 or 6 lines (got {len(blines)})")
    if any(not re.match(r"^[^-*:][^:]{1,40}:\s+\S", l) for l in blines):
        hard.append('every bullet must be "Short Label: one sentence" without "-" or "*" at the start')
    pairs = [p for p in re.split(r"\n\s*\n", faq.strip()) if p.strip()]
    if not 4 <= len(pairs) <= 6:
        hard.append(f"FAQ must have 4 to 6 questions (got {len(pairs)})")
    if any(len(p.strip().splitlines()) < 2 or not p.strip().splitlines()[0].rstrip().endswith("?") for p in pairs):
        hard.append("every FAQ item must be a question line ending in ? then the answer, with an empty line between")
    if re.search(r"^\s*(Q|A)\s*[:.]", faq, re.I | re.M):
        hard.append('FAQ must not use "Q:" or "A:"')
    slines = [l for l in specs.splitlines() if l.strip()]
    if len(slines) < 4 or slines[3].strip() != "Brand : Pretty and Practical":
        hard.append('specifications line 4 must be exactly "Brand : Pretty and Practical"')
    if any(" : " not in l for l in slines):
        hard.append('every specification line must be "Name : Value" with a space on both sides of the colon')

    # ---- images
    images = data.get("images") or []
    names = [str(i.get("original", "")).strip() for i in images]
    lost = [n for n in image_names if n not in names]
    if lost or len(images) != len(image_names):
        hard.append(f"the image list must have exactly the {len(image_names)} images of product.json"
                    + (f"; missing: {', '.join(lost)}" if lost else ""))
    new_names = [str(i.get("new", "")).strip() for i in images]
    if any(not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*-\d{2}\.(?:jpg|jpeg|png|webp)", n) for n in new_names):
        hard.append('every new image file name must be lowercase words with "-" and a 2-digit number, e.g. '
                    'golf-travel-bag-black-03.jpg')
    if len(set(new_names)) != len(new_names):
        hard.append("new image file names must all be different")
    bases = [re.sub(r"-\d{2}\.(?:jpg|jpeg|png|webp)$", "", n) for n in new_names]
    same = sorted({b for b in bases[1:] if bases[1:].count(b) > 1})
    if same:
        soft.append("image file names only differ by the number (" + ", ".join(same[:3]) + "): give every image "
                    "its own name with 1 to 3 words for what that image shows, e.g. corner-computer-desk-black-"
                    "drawer-02.jpg, corner-computer-desk-black-dimensions-03.jpg")
    if any(re.search(r"(^|-)(image|photo|picture|pic)(-|$)", b) for b in bases):
        soft.append('image file names must not use the words "image", "photo" or "picture"')
    short_alts = [k for k, i in enumerate(images, 1) if not 8 <= len(str(i.get("alt", "")).split()) <= 15]
    if short_alts:
        hard.append(f"alt texts must be 8 to 15 words (images {', '.join(map(str, short_alts))})")
    if re.search(r"\bimage\s*\d", " ".join(str(i.get("alt", "")) for i in images), re.I):
        hard.append('alt texts must not mention the "IMAGE n" label')
    if images and str(images[0].get("alt", "")).strip() != c(39):
        hard.append("col 39 Image alt text must be the alt text of image 1")

    # ---- SEO and GEO quality
    copied = copied_phrases(" ".join([desc, bullets, faq]), sheet_text)
    if copied:
        soft.append("these phrases are copied word for word from the supplier text; rewrite them in your own words "
                    "(same facts): " + "; ".join(f'"{p}"' for p in copied[:6]))
    keyword = main_keyword(title)
    first = re.split(r"(?<=[.!?])\s", plain, maxsplit=1)[0] if plain else ""
    if keyword and keyword not in " ".join(_words(first)):
        soft.append(f'the first sentence of the description must contain the main keyword "{keyword}"')
    if first and not re.search(r"\d", first):
        soft.append("the first sentence must be a direct answer with 2 or 3 hard facts with numbers (size, weight ...)")
    if keyword and keyword not in " ".join(_words(c(42))):
        soft.append(f'the SEO title must start with the main keyword "{keyword}"')
    if keyword and keyword not in " ".join(_words(c(43))):
        soft.append(f'the SEO description must contain the main keyword "{keyword}"')
    faq_low = faq.lower()
    if re.search(r"net weight|weight\s*:", sheet_text, re.I) and not re.search(r"\bkg\b|\bweigh", faq_low):
        soft.append("the FAQ must answer how much it weighs (the sheet has the weight)")
    if re.search(r"dimension|size|\bcm\b", sheet_text, re.I) and not re.search(r"\bcm\b|\bsize\b|measure", faq_low):
        soft.append("the FAQ must answer its size with the exact numbers from the sheet")
    if re.search(r"package|includ|in the box", sheet_text, re.I) and not re.search(r"includ|package|in the box|come with", faq_low):
        soft.append("the FAQ must answer what is in the package")
    return hard, soft
