"""Small taxonomy files for the Claude project context: category names only, the groups this store sells in."""
import re
from pathlib import Path

HERE = Path(__file__).parent
OUT = HERE.parents[1] / "Claude Project Files"
GROUPS = (
    "Furniture", "Home & Garden > Lawn & Garden", "Home & Garden > Decor", "Home & Garden > Household Supplies",
    "Home & Garden > Kitchen & Dining", "Home & Garden > Bathroom Accessories", "Home & Garden > Fireplace & Wood Stove",
    "Home & Garden > Lighting", "Home & Garden > Pool & Spa", "Home & Garden > Linens & Bedding",
    "Home & Garden > Outdoor Heating", "Home & Garden > Household Appliances", "Home & Garden > Parasols",
    "Toys & Games", "Baby & Toddler > Baby Toys & Activity Equipment", "Baby & Toddler > Baby Safety",
    "Baby & Toddler > Baby Transport", "Animals & Pet Supplies > Pet Supplies", "Sporting Goods > Outdoor Recreation",
    "Sporting Goods > Fitness & General Exercise Equipment", "Sporting Goods > Athletics", "Sporting Goods > Indoor Games",
    "Luggage & Bags", "Hardware > Tools", "Hardware > Hardware Accessories", "Hardware > Fencing & Barriers",
    "Hardware > Tool Accessories", "Health & Beauty > Health Care > Mobility & Accessibility",
    "Health & Beauty > Personal Care > Massage & Relaxation", "Electronics > Arcade Equipment",
    "Arts & Entertainment > Party & Celebration", "Business & Industrial > Food Service", "Office Supplies > Office Carts",
    "Electronics > Video > Video Accessories > Television Parts & Accessories > TV & Monitor Mounts",
    "Electronics > Electronics Accessories > Computer Accessories > Computer Risers & Stands",
    "Health & Beauty > Health Care > Biometric Monitors", "Health & Beauty > Personal Care > Cosmetics > Cosmetic Tools > Makeup Tools > Face Mirrors",
    "Toys & Games > Puzzles", "Home & Garden > Outdoor Heating", "Sporting Goods > Exercise & Fitness",
    "Religious & Ceremonial > Wedding Ceremony Supplies", "Business & Industrial > Agriculture > Animal Husbandry",
)
# deep spare-part and consumable branches nobody lists furniture under
DROP = re.compile(r"(Seeds|Fertilizers|Herbicides|Pesticides|Fishing|Hunting|Plants > Indoor|Musical Instrument|Ammunition|"
                  r"Firearm|Equestrian|Diving|Surf|Ski|Snowboard|Kitchen Appliance Accessories > (?!Outdoor Grill)|"
                  r"Cookware|Bakeware|Small Kitchen Appliances|Food & Beverage Carriers > Lunch|Pool Cleaning|"
                  r"Laundry Detergent|Pest Control)", re.I)


def keep(cat):
    return cat.startswith(GROUPS) and not DROP.search(cat)


def write(name, cats, title):
    OUT.mkdir(exist_ok=True)
    path = OUT / name
    path.write_text(title + "\n" + "\n".join(cats) + "\n", encoding="utf-8")
    print(f"{path}  {len(cats)} categories, {path.stat().st_size // 1024} KB")


shop = sorted(l.split(" : ", 1)[1].strip() for l in open(HERE / "shopify_taxonomy.txt", encoding="utf-8")
              if " : " in l and not l.startswith("#"))
goog = sorted(l.strip() for l in open(HERE / "google_taxonomy.txt", encoding="utf-8")
              if l.strip() and not l.startswith("#"))
write("shopify_categories.txt", [c for c in shop if keep(c)],
      "# Official Shopify product categories (2026-11), only the groups this store sells in. Column 5 "
      "'Product category' must be one exact line from this file: the deepest one that fits the product.")
write("google_categories.txt", [c for c in goog if keep(c)],
      "# Official Google product categories, only the groups this store sells in. Column 45 'Google product "
      "category' must be one exact line from this file: the deepest one that fits the product.")
