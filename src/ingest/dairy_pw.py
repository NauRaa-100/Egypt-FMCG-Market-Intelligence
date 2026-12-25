
#---------------------------------Dairy - Cheese , Eggs--------------------------------
#--------------------------------------------------------------------------------------

#D1

from datetime import datetime
from pathlib import Path
import re
import time
from urllib.parse import urljoin
import bs4
import pandas as pd
import requests
import shutil
import random




BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/dairy-eggs"
START_PAGE = 1
END_PAGE = 26  
STOP_AFTER_EMPTY_PAGES = 2

SOURCE_NAME = "Fattuta"
CATEGORY_NAME = "Dairy & Eggs"

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D1_OUTPUT_FILE = OUTPUT_DIR / "fattuta_d1_dairy_eggs_master.xlsx"
D1_CHECKPOINT_FILE = OUTPUT_DIR / "fattuta_d1_dairy_eggs_checkpoint.xlsx"

FETCH_PRODUCT_PAGE_FOR_BARCODE = True

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
}

BRANDS = [
    "Juhayna",
    "Almarai",
    "Domty",
    "Panda",
    "Lactel",
    "President",
    "Président",
    "Kiri",
    "Laughing Cow",
    "The Laughing Cow",
    "La Vache qui rit",
    "Cheesy",
    "Teama",
    "Abu El Walad",
    "Dina Farms",
    "Beyti",
    "Lamada",
    "Nadec",
    "Danone",
    "Activia",
    "Arla",
    "Puck",
    "Kraft",
    "Anchor",
    "Lurpak",
    "Farm Frites",
    "Green Land",
    "Tiba",
    "El Maraee",
    "Baladna",
    "Al Taie",
    "Mleiha",
    "Organic Nation",
    "Sekem",
    "Farm Fresh",
]

MANUFACTURERS = {
    "Juhayna": "Juhayna Food Industries",
    "Beyti": "Almarai / Beyti (Egypt)",
    "Almarai": "Almarai Company",
    "Domty": "Arabian Food Industries (Domty)",
    "Panda": "Arab Dairy (Panda)",
    "Lactel": "Lactalis Group",
    "President": "Lactalis Group (Président)",
    "Président": "Lactalis Group (Président)",
    "Kiri": "Bel Group",
    "Laughing Cow": "Bel Group",
    "The Laughing Cow": "Bel Group",
    "La Vache qui rit": "Bel Group",
    "Cheesy": "Arab Dairy / Local",
    "Teama": "Teama Dairy",
    "Dina Farms": "Dina Farms",
    "Danone": "Danone Egypt",
    "Activia": "Danone Egypt",
    "Arla": "Arla Foods",
    "Puck": "Arla Foods",
    "Kraft": "Mondelēz International",
    "Anchor": "Fonterra",
    "Lurpak": "Arla Foods",
    "Sekem": "Sekem Group",
}

D1_COLUMNS = [
    "raw_record_id",
    "source_name",
    "source_product_id",
    "source_barcode",
    "source_product_name",
    "source_brand_name",
    "source_category",
    "source_pack_size_text",
    "source_package_type",
    "source_variant_text",
    "source_manufacturer_text",
    "collected_at",
]


def build_page_url(base_url: str, page_num: int) -> str:
  if page_num == 1:
    return base_url
  sep = "&" if "?" in base_url else "?"
  return f"{base_url}{sep}page={page_num}"


def extract_product_id_from_url(url: str) -> str:
  clean = (url or "").split("?")[0].rstrip("/")
  slug = clean.split("/")[-1] if clean else ""
  m = re.search(r"-([a-zA-Z0-9]+)$", slug)
  return m.group(1) if m else ""


def extract_size(name: str) -> str:
  m = re.search(
      r"(\d+(?:\.\d+)?\s*(?:kg|kilo|g|gm|gram|grams|l|liter|litres|ml|pcs|eggs|pack))\b",
      name,
      re.IGNORECASE,
  )
  if not m:
    return "-"
  val = re.sub(r"\s+", " ", m.group(1).strip())
  val = re.sub(r"\b(liter|litres)\b", "L", val, flags=re.IGNORECASE)
  val = re.sub(r"\b(gm|gram|grams)\b", "g", val, flags=re.IGNORECASE)
  val = re.sub(r"\bkilo\b", "kg", val, flags=re.IGNORECASE)
  val = re.sub(r"\bml\b", "ml", val, flags=re.IGNORECASE)
  return val


def extract_brand(name: str) -> str:
  lower_name = name.lower()
  for b in sorted(BRANDS, key=len, reverse=True):
    if re.search(r"\b" + re.escape(b.lower()) + r"\b", lower_name):
      if b.lower() in ("président", "president"):
        return "President"
      if b.lower() in ("the laughing cow", "la vache qui rit"):
        return "Laughing Cow"
      return b
  first_word = name.split()[0] if name.split() else ""
  return "" if re.fullmatch(r"[\d.,]+", first_word) else first_word


def extract_package(name: str, size: str) -> str:
  n = name.lower()
  if "egg" in n or "eggs" in n:
    return "Egg Carton / Tray"
  if "tetra" in n or "carton" in n or "brick" in n:
    return "Carton / Tetra Pak"
  if "tub" in n or "cup" in n or "pot" in n:
    return "Tub / Cup"
  if "slice" in n or "slices" in n:
    return "Sliced Pack"
  if "foil" in n or "triangle" in n or "portion" in n:
    return "Foil Portions"
  if "block" in n or "wedge" in n:
    return "Block / Foil Wrap"
  if "bottle" in n:
    return "Bottle"
  if any(u in size.lower() for u in ("l", "ml")):
    return "Carton / Bottle"
  if any(u in size.lower() for u in ("g", "kg")):
    return "Tub / Pack"
  return "-"


def extract_variant(name: str, brand: str) -> str:
  cleaned = name
  if brand:
    cleaned = re.sub(
        r"\b" + re.escape(brand) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  stopwords = [
      "Full Cream",
      "Full Fat",
      "Low Fat",
      "Skimmed",
      "Skim",
      "Lactose Free",
      "Fresh Milk",
      "UHT Milk",
      "Milk",
      "Cheese",
      "Processed Cheese",
      "Cream Cheese",
      "Feta Cheese",
      "Cheddar",
      "Mozzarella",
      "Yogurt",
      "Yoghurt",
      "Butter",
      "Ghee",
      "Labneh",
      "Eggs",
      "Egg",
      "Pack",
      "kg",
      "g",
      "ml",
      "L",
  ]
  for word in stopwords:
    cleaned = re.sub(
        r"\b" + re.escape(word) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  cleaned = re.sub(
      r"\d+(?:\.\d+)?\s*(?:kg|g|l|ml|pcs|eggs)\b", "", cleaned, flags=re.IGNORECASE
  )
  cleaned = re.sub(r"\s+", " ", cleaned).strip(" -·/,")
  return cleaned if cleaned else "Classic / Regular"


def fetch_barcode_from_product_page(product_url: str) -> str:
  if not product_url:
    return ""
  try:
    resp = requests.get(product_url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    soup = bs4.BeautifulSoup(resp.text, "html.parser")
    lines = [
        line.strip() for line in soup.get_text("\n").splitlines() if line.strip()
    ]
    for idx, line in enumerate(lines):
      if line.lower().startswith("barcode"):
        if ":" in line and len(line.split(":", 1)[1].strip()) > 0:
          return line.split(":", 1)[1].strip()
        if idx + 1 < len(lines):
          return lines[idx + 1]
    return ""
  except Exception:
    return ""


def parse_listing_row(tr, page_url: str) -> dict | None:
  link = tr.select_one('a[href*="/product/"]') or tr.select_one("a[href]")
  product_url = (
      urljoin(page_url, link["href"]) if link and link.has_attr("href") else ""
  )
  product_name = link.get_text(" ", strip=True) if link else ""

  cells = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
  if not product_name and cells:
    for c in cells:
      if c and "egp" not in c.lower() and not re.fullmatch(r"[\d.,\s]+", c):
        product_name = c
        break

  if not product_name:
    return None

  return {
      "product_name": product_name,
      "product_url": product_url,
      "source_product_id": extract_product_id_from_url(product_url),
  }


def run_d1() -> pd.DataFrame:
  OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

  records = []
  seen_ids = set()
  counter = 1
  empty_pages_streak = 0
  collected_date = datetime.now().strftime("%d/%m/%Y")

  for page_num in range(START_PAGE, END_PAGE + 1):
    page_url = build_page_url(BASE_CATEGORY_URL, page_num)
    try:
      resp = requests.get(page_url, headers=HEADERS, timeout=20)
      resp.raise_for_status()
      soup = bs4.BeautifulSoup(resp.text, "html.parser")
      rows = soup.select("table tbody tr") or soup.select("table tr")[1:]

      page_added = 0
      for tr in rows:
        item = parse_listing_row(tr, page_url)
        if not item:
          continue

        unique_key = item["source_product_id"] or item["product_name"].lower()
        if unique_key in seen_ids:
          continue
        seen_ids.add(unique_key)

        name = item["product_name"]
        brand = extract_brand(name)
        size = extract_size(name)
        package_type = extract_package(name, size)
        variant = extract_variant(name, brand)
        manufacturer = MANUFACTURERS.get(brand, "")
        barcode = (
            fetch_barcode_from_product_page(item["product_url"])
            if FETCH_PRODUCT_PAGE_FOR_BARCODE
            else ""
        )

        records.append({
            "raw_record_id": f"P{counter:06d}",
            "source_name": SOURCE_NAME,
            "source_product_id": item["source_product_id"],
            "source_barcode": barcode,
            "source_product_name": name,
            "source_brand_name": brand,
            "source_category": CATEGORY_NAME,
            "source_pack_size_text": size,
            "source_package_type": package_type,
            "source_variant_text": variant,
            "source_manufacturer_text": manufacturer,
            "collected_at": collected_date,
        })
        counter += 1
        page_added += 1

        if FETCH_PRODUCT_PAGE_FOR_BARCODE and item["product_url"]:
          time.sleep(0.8)

      print(f"[D1 Page {page_num}/{END_PAGE}] Added {page_added} products")

      if page_added == 0:
        empty_pages_streak += 1
        if empty_pages_streak >= STOP_AFTER_EMPTY_PAGES:
          print(
              f"Stopping early after {empty_pages_streak} empty/duplicate pages."
          )
          break
      else:
        empty_pages_streak = 0

      if page_num % 5 == 0 and records:
        pd.DataFrame(records, columns=D1_COLUMNS).to_excel(
            D1_CHECKPOINT_FILE, index=False
        )
        print(f"--- D1 Checkpoint saved ({len(records)} rows) ---")

    except Exception as e:
      print(f"[D1 Page {page_num}/{END_PAGE}] ERR: {e}")

    time.sleep(1.5)

  df_d1 = pd.DataFrame(records, columns=D1_COLUMNS)
  df_d1.to_excel(D1_OUTPUT_FILE, index=False)

  if D1_CHECKPOINT_FILE.exists():
    D1_CHECKPOINT_FILE.unlink()

  print(f"D1 Done! Total rows: {len(df_d1)} -> {D1_OUTPUT_FILE}")
  return df_d1


if __name__ == "__main__":
  run_d1()




#=======================================
#=======================================
#=======================================
#=======================================
#Merging files and backup 


BASE_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
FILE_MANUAL = BASE_DIR / "fattuta_d1_barcode_backfill_ckpt.xlsx"
FILE_MASTER = BASE_DIR / "fattuta_d1_dairy_eggs_master.xlsx"

BACKUP_DIR = BASE_DIR / "backups_merge"
OUT_MERGED = BASE_DIR / "fattuta_d1_dairy_eggs_merged_clean.xlsx"
OUT_REPORT = BASE_DIR / "merge_audit_report.xlsx"

KEY_COL = "source_product_id"


def make_backups() -> None:
  BACKUP_DIR.mkdir(parents=True, exist_ok=True)
  for f in (FILE_MANUAL, FILE_MASTER):
    if f.exists():
      shutil.copy2(f, BACKUP_DIR / f.name)
  print(f"Backups saved to: {BACKUP_DIR}")


def normalize_cols(df: pd.DataFrame) -> pd.DataFrame:
  df = df.copy()
  df.columns = [str(c).strip() for c in df.columns]
  return df


def load_excel_safe(path: Path, source_tag: str) -> pd.DataFrame:
  if not path.exists():
    raise FileNotFoundError(f"Missing file: {path}")
  df = pd.read_excel(path, dtype=str)
  df = normalize_cols(df)
  df["_source_file"] = source_tag
  df["_row_order"] = range(len(df))
  # Clean 'nan' strings if any
  for col in df.columns:
    df[col] = df[col].fillna("").astype(str).str.strip()
    df.loc[df[col].str.lower() == "nan", col] = ""
  return df


def row_completeness(row: pd.Series, ignore_cols: set[str]) -> int:
  return sum(1 for k, v in row.items() if k not in ignore_cols and v != "")


def main() -> None:
  make_backups()

  df_manual = load_excel_safe(FILE_MANUAL, "barcode_backfill_ckpt")
  df_master = load_excel_safe(FILE_MASTER, "dairy_eggs_master")

  print(f"Manual/ckpt rows: {len(df_manual)} | cols: {list(df_manual.columns)}")
  print(f"Master rows:       {len(df_master)} | cols: {list(df_master.columns)}")

  # Keep manual/ckpt first so its priority wins on ties
  combined = pd.concat([df_manual, df_master], ignore_index=True)

  # Separate rows that actually have a product_id from any broken/empty id rows
  has_id = combined[KEY_COL] != ""
  df_with_id = combined[has_id].copy()
  df_no_id = combined[~has_id].copy()

  # Priority: manual/ckpt (0) before master (1), higher completeness first, earlier row first
  ignore_cols = {"_source_file", "_row_order", "_priority", "_completeness"}
  df_with_id["_priority"] = df_with_id["_source_file"].map(
      {"barcode_backfill_ckpt": 0, "dairy_eggs_master": 1}
  ).fillna(2)
  df_with_id["_completeness"] = df_with_id.apply(
      lambda r: row_completeness(r, ignore_cols), axis=1
  )

  df_with_id = df_with_id.sort_values(
      by=["_priority", "_completeness", "_row_order"],
      ascending=[True, False, True],
  )

  # Audit overlaps before dropping
  ids_manual = set(df_manual[KEY_COL]) - {""}
  ids_master = set(df_master[KEY_COL]) - {""}
  overlap_ids = ids_manual & ids_master
  only_manual = ids_manual - ids_master
  only_master = ids_master - ids_manual

  before_dedup = len(df_with_id)
  df_dedup = df_with_id.drop_duplicates(subset=[KEY_COL], keep="first").copy()
  dropped_dupes = before_dedup - len(df_dedup)

  # Keep original order roughly: manual items in order, then new master-only items
  df_dedup = df_dedup.sort_values(by=["_priority", "_row_order"]).reset_index(
      drop=True
  )

  final_df = pd.concat([df_dedup, df_no_id], ignore_index=True)

  # Re-number raw_record_id cleanly
  if "raw_record_id" in final_df.columns:
    final_df["raw_record_id"] = [
        f"P{i:06d}" for i in range(1, len(final_df) + 1)
    ]

  # Drop helper columns for clean output
  clean_cols = [
      c
      for c in final_df.columns
      if c not in {"_source_file", "_row_order", "_priority", "_completeness"}
  ]
  final_out = final_df[clean_cols]
  final_out.to_excel(OUT_MERGED, index=False)

  # Save audit summary
  summary_df = pd.DataFrame([
      {"metric": "manual_ckpt_rows", "value": len(df_manual)},
      {"metric": "master_rows", "value": len(df_master)},
      {"metric": "unique_ids_in_manual", "value": len(ids_manual)},
      {"metric": "unique_ids_in_master", "value": len(ids_master)},
      {"metric": "overlapping_ids", "value": len(overlap_ids)},
      {"metric": "only_in_manual_ckpt", "value": len(only_manual)},
      {"metric": "only_in_master", "value": len(only_master)},
      {"metric": "rows_without_product_id", "value": len(df_no_id)},
      {"metric": "duplicate_rows_removed", "value": dropped_dupes},
      {"metric": "final_merged_rows", "value": len(final_out)},
  ])
  with pd.ExcelWriter(OUT_REPORT, engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="summary", index=False)
    pd.DataFrame({"source_product_id": sorted(only_master)}).to_excel(
        writer, sheet_name="only_in_master", index=False
    )
    pd.DataFrame({"source_product_id": sorted(only_manual)}).to_excel(
        writer, sheet_name="only_in_manual", index=False
    )

  print("=== MERGE SUMMARY ===")
  print(summary_df.to_string(index=False))
  print(f"Merged file: {OUT_MERGED}")
  print(f"Audit report: {OUT_REPORT}")


if __name__ == "__main__":
  main()



#=================================================
#=================================================
#=================================================
#=================================================

#D2

BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/dairy-eggs"
BASE_PRODUCT_URL = "https://fattuta.com/eg/en/product"
START_PAGE = 1
END_PAGE = 16

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page"

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D1_INPUT_FILE = OUTPUT_DIR / "fattuta_d1_dairy_eggs_merged_clean.xlsx"
D2_OUTPUT_FILE = OUTPUT_DIR / "fattuta_d2_dairy_eggs_stores_p1_p26.xlsx"
D2_CHECKPOINT_FILE = OUTPUT_DIR / "fattuta_d2_dairy_eggs_checkpoint.xlsx"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
    "Referer": BASE_CATEGORY_URL,
}

D2_COLUMNS = [
    "observation_id",
    "source_name",
    "source_product_id",
    "source_barcode",
    "product_name",
    "store",
    "price_egp",
    "unit_price_egp_litre",
    "availability",
    "last_updated_raw",
    "collected_at",
    "category_page",
    "product_url",
    "collection_method",
    "source_category_listing_lowest_price",
    "source_category_listing_unit_price",
    "source_category_listing_lowest_store",
]


def build_page_url(base_url: str, page_num: int) -> str:
  if page_num == 1:
    return base_url
  sep = "&" if "?" in base_url else "?"
  return f"{base_url}{sep}page={page_num}"


def parse_float(text: str):
  m = re.search(r"([\d,.]+)", text or "")
  return float(m.group(1).replace(",", "")) if m else None


def extract_product_id_from_url(url: str) -> str:
  clean = (url or "").split("?")[0].rstrip("/")
  slug = clean.split("/")[-1] if clean else ""
  m = re.search(r"-([a-zA-Z0-9]+)$", slug)
  return m.group(1) if m else ""


def fetch_html(session: requests.Session, url: str, retries: int = 3) -> str:
  for attempt in range(1, retries + 1):
    resp = session.get(url, headers=HEADERS, timeout=25)
    if resp.status_code == 403:
      wait = 20 * attempt + random.uniform(2, 6)
      print(f"[403] {url} -> sleeping {wait:.1f}s ({attempt}/{retries})")
      time.sleep(wait)
      continue
    resp.raise_for_status()
    return resp.text
  raise requests.HTTPError(f"403 Forbidden after {retries} retries: {url}")


def load_products_from_d1() -> list[dict]:
  if not D1_INPUT_FILE.exists():
    return []
  df = pd.read_excel(D1_INPUT_FILE, dtype=str).fillna("")
  items = []
  seen = set()
  for _, row in df.iterrows():
    pid = str(row.get("source_product_id", "")).strip()
    name = str(row.get("source_product_name", "")).strip()
    if not pid or pid in seen:
      continue
    seen.add(pid)
    slug = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")
    url = (
        f"{BASE_PRODUCT_URL}/{slug}-{pid}"
        if slug
        else f"{BASE_PRODUCT_URL}/{pid}"
    )
    items.append({
        "category_page": "",
        "product_url": url,
        "source_product_id": pid,
        "source_category_listing_lowest_price": parse_float(
            str(row.get("Price_eg", ""))
        ),
        "source_category_listing_unit_price": None,
        "source_category_listing_lowest_store": str(
            row.get("Store_name", "")
        ).strip(),
    })
  return items


def collect_category_products(
    session: requests.Session, base_url: str, start_page: int, end_page: int
) -> list[dict]:
  seen_urls = set()
  items = []

  for page_num in range(start_page, end_page + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      html = fetch_html(session, page_url)
      soup = bs4.BeautifulSoup(html, "html.parser")
      links = soup.select('a[href*="/product/"]')

      page_count = 0
      for a in links:
        href = a.get("href", "")
        if not href:
          continue
        product_url = urljoin(page_url, href).split("?")[0]
        if product_url in seen_urls:
          continue
        seen_urls.add(product_url)
        items.append({
            "category_page": page_num,
            "product_url": product_url,
            "source_product_id": extract_product_id_from_url(product_url),
            "source_category_listing_lowest_price": None,
            "source_category_listing_unit_price": None,
            "source_category_listing_lowest_store": "",
        })
        page_count += 1

      print(f"[Listing Page {page_num}/{end_page}] Found {page_count} products")
    except Exception as e:
      print(f"[Listing Page {page_num}/{end_page}] ERR: {e}")

    time.sleep(random.uniform(2.5, 5.0))

  return items


def parse_product_page_observations(
    session: requests.Session, meta: dict, obs_start_idx: int, collected_date: str
) -> list[dict]:
  html = fetch_html(session, meta["product_url"])
  soup = bs4.BeautifulSoup(html, "html.parser")

  lines = [
      line.strip() for line in soup.get_text("\n").splitlines() if line.strip()
  ]

  title = ""
  h1 = soup.find("h1")
  if h1:
    title = h1.get_text(" ", strip=True)
  if not title:
    for idx, line in enumerate(lines):
      if line.lower().startswith("barcode") and idx >= 1:
        title = lines[idx - 1]
        break

  barcode = ""
  for idx, line in enumerate(lines):
    if line.lower().startswith("barcode"):
      if ":" in line and len(line.split(":", 1)[1].strip()) > 0:
        barcode = line.split(":", 1)[1].strip()
      elif idx + 1 < len(lines):
        barcode = lines[idx + 1]
      break

  observations = []
  obs_counter = obs_start_idx
  price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)\s*·?$")

  for idx, line in enumerate(lines):
    m = price_pattern.match(line)
    if not m:
      continue

    store = m.group(1).strip()
    price_egp = float(m.group(2).replace(",", ""))
    next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
    next_2 = lines[idx + 2] if idx + 2 < len(lines) else ""

    unit_price_litre = None
    last_updated_raw = ""
    availability = ""

    if "litre" in next_line.lower() or "liter" in next_line.lower():
      unit_price_litre = parse_float(next_line)
      last_updated_raw = next_2
    else:
      last_updated_raw = next_line

    window_text = " ".join(
        lines[max(0, idx - 2) : min(len(lines), idx + 5)]
    ).lower()
    if "out of stock" in window_text:
      availability = "Out of stock"
    elif "in stock" in window_text:
      availability = "In stock"

    observations.append({
        "observation_id": f"OBS{obs_counter:06d}",
        "source_name": SOURCE_NAME,
        "source_product_id": meta["source_product_id"],
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_price_litre,
        "availability": availability,
        "last_updated_raw": last_updated_raw,
        "collected_at": collected_date,
        "category_page": meta["category_page"],
        "product_url": meta["product_url"],
        "collection_method": COLLECTION_METHOD,
        "source_category_listing_lowest_price": meta[
            "source_category_listing_lowest_price"
        ],
        "source_category_listing_unit_price": meta[
            "source_category_listing_unit_price"
        ],
        "source_category_listing_lowest_store": meta[
            "source_category_listing_lowest_store"
        ],
    })
    obs_counter += 1

  return observations


def run_d2() -> pd.DataFrame:
  OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
  session = requests.Session()

  products = load_products_from_d1()
  if products:
    print(f"Loaded {len(products)} products from D1 merged file.")
  else:
    products = collect_category_products(
        session, BASE_CATEGORY_URL, START_PAGE, END_PAGE
    )
    print(f"Collected {len(products)} products from category pages.")

  all_obs = []
  done_urls = set()

  if D2_CHECKPOINT_FILE.exists():
    ckpt_df = pd.read_excel(D2_CHECKPOINT_FILE, dtype=str).fillna("")
    all_obs = ckpt_df.to_dict("records")
    done_urls = set(ckpt_df["product_url"].tolist())
    print(f"Resuming from checkpoint: {len(all_obs)} rows.")

  obs_counter = len(all_obs) + 1
  collected_date = datetime.now().strftime("%d/%m/%Y")
  total = len(products)
  consecutive_403 = 0

  for i, meta in enumerate(products, start=1):
    if meta["product_url"] in done_urls:
      continue
    try:
      obs_list = parse_product_page_observations(
          session, meta, obs_counter, collected_date
      )
      all_obs.extend(obs_list)
      obs_counter += len(obs_list)
      consecutive_403 = 0
      print(
          f"[{i}/{total}] (P{meta['category_page']}) OK - {len(obs_list)} stores"
      )
    except requests.HTTPError as e:
      print(f"[{i}/{total}] HTTP ERR - {meta['product_url']}: {e}")
      if "403" in str(e):
        consecutive_403 += 1
        if consecutive_403 >= 5:
          print("Too many consecutive 403s. Saving checkpoint and stopping.")
          break
    except Exception as e:
      print(f"[{i}/{total}] ERR - {meta['product_url']}: {e}")

    if i % 25 == 0 and all_obs:
      pd.DataFrame(all_obs, columns=D2_COLUMNS).to_excel(
          D2_CHECKPOINT_FILE, index=False
      )
      print(f"--- D2 Checkpoint saved ({len(all_obs)} rows) ---")

    time.sleep(random.uniform(2.0, 4.5))

  df_d2 = pd.DataFrame(all_obs, columns=D2_COLUMNS)
  df_d2.to_excel(D2_OUTPUT_FILE, index=False)
  print(f"D2 Done! Total rows: {len(df_d2)} -> {D2_OUTPUT_FILE}")
  return df_d2


if __name__ == "__main__":
  run_d2()



#======================================
#======================================
#======================================
#======================================


BASE_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D1_FILE = BASE_DIR / "fattuta_d1_dairy_eggs_merged_clean.xlsx"
D2_FILE = BASE_DIR / "fattuta_d2_dairy_eggs_stores_p1_p26.xlsx"
CKPT_FILE = BASE_DIR / "fattuta_d2_dairy_eggs_checkpoint.xlsx"

ARCHIVE_DIR = BASE_DIR / "archive_d2"
CLEAN_D2_FILE = BASE_DIR / "fattuta_d2_dairy_eggs_stores_clean.xlsx"
PENDING_IDS_FILE = BASE_DIR / "d2_pending_product_ids.xlsx"


def main() -> None:
  ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

  frames = []
  for path in (D2_FILE, CKPT_FILE):
    if path.exists():
      shutil.copy2(path, ARCHIVE_DIR / path.name)
      df = pd.read_excel(path, dtype=str).fillna("")
      frames.append(df)

  if not frames:
    print("No D2 files found.")
    return

  merged = pd.concat(frames, ignore_index=True)
  for col in merged.columns:
    merged[col] = merged[col].astype(str).str.strip()

  dedup_cols = [
      c
      for c in ("source_product_id", "store", "price_egp")
      if c in merged.columns
  ]
  before = len(merged)
  merged = merged.drop_duplicates(subset=dedup_cols, keep="first").reset_index(
      drop=True
  )

  if "observation_id" in merged.columns:
    merged["observation_id"] = [
        f"OBS{i:06d}" for i in range(1, len(merged) + 1)
    ]

  merged.to_excel(CLEAN_D2_FILE, index=False)

  # Archive raw files so only the clean file stays in the main folder
  for path in (D2_FILE, CKPT_FILE):
    if path.exists():
      path.unlink()

  covered_ids = set(merged.get("source_product_id", pd.Series(dtype=str))) - {
      ""
  }
  pending_df = pd.DataFrame(columns=["source_product_id", "source_product_name"])

  if D1_FILE.exists():
    d1 = pd.read_excel(D1_FILE, dtype=str).fillna("")
    d1["source_product_id"] = d1["source_product_id"].astype(str).str.strip()
    pending_df = d1[~d1["source_product_id"].isin(covered_ids)].copy()
    pending_df.to_excel(PENDING_IDS_FILE, index=False)
    print(f"D1 total: {len(d1)} | Covered in D2: {len(covered_ids)} | Pending: {len(pending_df)}")

  print(f"Removed duplicates: {before - len(merged)}")
  print(f"Single clean file: {CLEAN_D2_FILE} ({len(merged)} rows)")
  print(f"Raw backups moved to: {ARCHIVE_DIR}")


if __name__ == "__main__":
  main()



#==================================================
#==================================================
#==================================================
#==================================================

#D2


BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/dairy-eggs"
SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page"

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D1_FILE = OUTPUT_DIR / "fattuta_d1_dairy_eggs_merged_clean.xlsx"
CLEAN_D2_FILE = OUTPUT_DIR / "fattuta_d2_dairy_eggs_stores_clean.xlsx"
PENDING_FILE = OUTPUT_DIR / "d2_pending_product_ids.xlsx"
CKPT_FILE = OUTPUT_DIR / "fattuta_d2_dairy_eggs_checkpoint.xlsx"
ARCHIVE_DIR = OUTPUT_DIR / "archive_d2"

BATCH_LIMIT = 50 

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
    "Referer": BASE_CATEGORY_URL,
}

D2_COLUMNS = [
    "observation_id",
    "source_name",
    "source_product_id",
    "source_barcode",
    "product_name",
    "store",
    "price_egp",
    "unit_price_egp_litre",
    "availability",
    "last_updated_raw",
    "collected_at",
    "category_page",
    "product_url",
    "collection_method",
    "source_category_listing_lowest_price",
    "source_category_listing_unit_price",
    "source_category_listing_lowest_store",
]


def parse_float(text: str):
  m = re.search(r"([\d,.]+)", text or "")
  return float(m.group(1).replace(",", "")) if m else None


def build_product_url(pid: str, name: str) -> str:
  slug = re.sub(r"[^a-z0-9]+", "-", (name or "").lower()).strip("-")
  return (
      f"https://fattuta.com/eg/en/product/{slug}-{pid}"
      if slug
      else f"https://fattuta.com/eg/en/product/{pid}"
  )


def fetch_html(session: requests.Session, url: str, retries: int = 2) -> str:
  for attempt in range(1, retries + 1):
    resp = session.get(url, headers=HEADERS, timeout=25)
    if resp.status_code == 403:
      wait = 15 * attempt + random.uniform(1, 4)
      time.sleep(wait)
      continue
    resp.raise_for_status()
    return resp.text
  raise requests.HTTPError(f"403 Forbidden: {url}")


def parse_product_obs(
    session: requests.Session, pid: str, url: str, collected_date: str
) -> list[dict]:
  html = fetch_html(session, url)
  soup = bs4.BeautifulSoup(html, "html.parser")
  lines = [
      line.strip() for line in soup.get_text("\n").splitlines() if line.strip()
  ]

  title = soup.find("h1").get_text(" ", strip=True) if soup.find("h1") else ""
  barcode = ""
  for idx, line in enumerate(lines):
    if line.lower().startswith("barcode"):
      if ":" in line and line.split(":", 1)[1].strip():
        barcode = line.split(":", 1)[1].strip()
      elif idx + 1 < len(lines):
        barcode = lines[idx + 1]
      break

  price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)\s*·?$")
  obs = []
  for idx, line in enumerate(lines):
    m = price_pattern.match(line)
    if not m:
      continue
    store = m.group(1).strip()
    price_egp = float(m.group(2).replace(",", ""))
    next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
    next_2 = lines[idx + 2] if idx + 2 < len(lines) else ""
    unit_price = (
        parse_float(next_line)
        if ("litre" in next_line.lower() or "liter" in next_line.lower())
        else None
    )
    last_updated = next_2 if unit_price is not None else next_line
    win = " ".join(
        lines[max(0, idx - 2) : min(len(lines), idx + 5)]
    ).lower()
    avail = (
        "Out of stock"
        if "out of stock" in win
        else ("In stock" if "in stock" in win else "")
    )

    obs.append({
        "observation_id": "",
        "source_name": SOURCE_NAME,
        "source_product_id": pid,
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_price,
        "availability": avail,
        "last_updated_raw": last_updated,
        "collected_at": collected_date,
        "category_page": "",
        "product_url": url,
        "collection_method": COLLECTION_METHOD,
        "source_category_listing_lowest_price": None,
        "source_category_listing_unit_price": None,
        "source_category_listing_lowest_store": "",
    })
  return obs


def main() -> None:
  ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

  # 1) Consolidate any existing raw D2 + checkpoint into CLEAN_D2_FILE
  raw_d2 = OUTPUT_DIR / "fattuta_d2_dairy_eggs_stores_p1_p26.xlsx"
  frames = []
  for f in (CLEAN_D2_FILE, raw_d2, CKPT_FILE):
    if f.exists():
      if f != CLEAN_D2_FILE:
        shutil.copy2(f, ARCHIVE_DIR / f.name)
      frames.append(pd.read_excel(f, dtype=str).fillna(""))

  base_df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=D2_COLUMNS)
  for c in D2_COLUMNS:
    if c not in base_df.columns:
      base_df[c] = ""
  base_df = base_df[D2_COLUMNS].drop_duplicates(
      subset=["source_product_id", "store", "price_egp"], keep="first"
  )

  # 2) Build pending list from D1
  d1 = pd.read_excel(D1_FILE, dtype=str).fillna("")
  covered = set(base_df["source_product_id"].astype(str).str.strip()) - {""}
  pending = d1[~d1["source_product_id"].isin(covered)].copy()
  pending.to_excel(PENDING_FILE, index=False)

  if pending.empty:
    print("All D1 products are already covered in D2!")
  else:
    session = requests.Session()
    collected_date = datetime.now().strftime("%d/%m/%Y")
    new_rows = []
    streak_403 = 0

    for _, row in pending.head(BATCH_LIMIT).iterrows():
      pid = str(row["source_product_id"]).strip()
      name = str(row.get("source_product_name", "")).strip()
      url = build_product_url(pid, name)
      try:
        obs = parse_product_obs(session, pid, url, collected_date)
        new_rows.extend(obs)
        streak_403 = 0
        print(f"[OK] {pid} -> {len(obs)} stores")
      except requests.HTTPError as e:
        print(f"[403] {pid}: {e}")
        streak_403 += 1
        if streak_403 >= 5:
          print("Stopping batch early due to 403.")
          break
      except Exception as e:
        print(f"[ERR] {pid}: {e}")
      time.sleep(random.uniform(2.5, 5.0))

    if new_rows:
      base_df = pd.concat(
          [base_df, pd.DataFrame(new_rows, columns=D2_COLUMNS)],
          ignore_index=True,
      ).drop_duplicates(
          subset=["source_product_id", "store", "price_egp"], keep="first"
      )

  base_df = base_df.reset_index(drop=True)
  base_df["observation_id"] = [f"OBS{i:06d}" for i in range(1, len(base_df) + 1)]
  base_df.to_excel(CLEAN_D2_FILE, index=False)

  for f in (raw_d2, CKPT_FILE):
    if f.exists():
      f.unlink()

  # Refresh pending after batch
  covered = set(base_df["source_product_id"].astype(str).str.strip()) - {""}
  pending_after = d1[~d1["source_product_id"].isin(covered)]
  pending_after.to_excel(PENDING_FILE, index=False)

  print(f"Clean D2 saved: {CLEAN_D2_FILE} ({len(base_df)} rows)")
  print(f"Remaining pending products: {len(pending_after)}")


if __name__ == "__main__":
  main()


#================================================
#================================================
#================================================
#================================================

#D3

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D2_FILES = [
    OUTPUT_DIR / "fattuta_d2_dairy_eggs_stores_clean.xlsx",
    OUTPUT_DIR / "archive_d2" / "fattuta_d2_dairy_eggs_stores_p1_p26.xlsx",
    OUTPUT_DIR / "archive_d2" / "fattuta_d2_dairy_eggs_checkpoint.xlsx",
]
D1_FILE = OUTPUT_DIR / "fattuta_d1_dairy_eggs_merged_clean.xlsx"
D3_OUTPUT_FILE = OUTPUT_DIR / "dairy_d3_retailer_master.xlsx"
D3_BACKUP_FILE = OUTPUT_DIR / "backups_merge" / "dairy_d3_retailer_master_bak.xlsx"

DEFAULT_COUNTRY = "Egypt"

D3_COLUMNS = [
    "retailer_id",
    "retailer_name",
    "retailer_group",
    "retailer_type",
    "retailer_country",
    "retailer_website",
]

CHAIN_CANONICAL_MAP = {
    "carrefour": "Carrefour",
    "carrefour egypt": "Carrefour",
    "hyperone": "HyperOne",
    "hyper one": "HyperOne",
    "seoudi": "Seoudi Supermarket",
    "seoudi supermarket": "Seoudi Supermarket",
    "kazyon": "Kazyon",
    "zahran": "Zahran Market",
    "zahran market": "Zahran Market",
    "metro": "Metro Markets",
    "metro markets": "Metro Markets",
    "kheir zaman": "Kheir Zaman",
    "spinneys": "Spinneys",
    "fathalla": "Fathalla",
    "mahmoud elfar": "Mahmoud Elfar",
    "mahmoud": "Mahmoud Elfar",
    "panda": "Panda",
    "breadfast": "Breadfast",
    "rabbit": "Rabbit",
    "talabat mart": "talabat Mart",
    "el fergani": "El Fergany",
    "el fergany": "El Fergany",
    "amazon now": "Amazon Now",
    "gourmet": "Gourmet Egypt",
    "gourmet egypt": "Gourmet Egypt",
}

VERIFIED_RETAILER_META = {
    "Carrefour": {
        "retailer_type": "Hypermarket",
        "retailer_country": "Egypt",
        "retailer_website": "https://www.carrefouregypt.com",
    },
    "Breadfast": {
        "retailer_type": "Q-Commerce",
        "retailer_country": "Egypt",
        "retailer_website": "https://breadfast.com",
    },
    "Rabbit": {
        "retailer_type": "Q-Commerce",
        "retailer_country": "Egypt",
        "retailer_website": "https://rabbitmart.com",
    },
}


def normalize_retailer_name(raw_name: str) -> str:
  cleaned = re.sub(r"\s+", " ", str(raw_name or "")).strip()
  if not cleaned or cleaned.lower() in {"nan", "none", "history"}:
    return ""

  cleaned = cleaned.split("·")[0].strip()
  cleaned = re.sub(
      r"\s*\(history\)\s*$", "", cleaned, flags=re.IGNORECASE
  ).strip()
  cleaned = re.sub(
      r"\b(Cheapest|Lowest price|Price being updated|In stock|Out of stock)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  ).strip(" -·|")

  key = re.sub(r"[^a-z0-9\s]", " ", cleaned.lower())
  key = re.sub(r"\s+", " ", key).strip()
  if not key:
    return ""

  if key in CHAIN_CANONICAL_MAP:
    return CHAIN_CANONICAL_MAP[key]

  for k, canonical in CHAIN_CANONICAL_MAP.items():
    if re.search(r"\b" + re.escape(k) + r"\b", key):
      return canonical

  return cleaned


def extract_stores_from_d2(paths: list[Path]) -> list[str]:
  for path in paths:
    if not path.exists():
      continue
    df = pd.read_excel(path, dtype=str).fillna("")
    if df.empty:
      continue
    stores = []
    if "store" in df.columns:
      stores.extend(df["store"].tolist())
    if "source_category_listing_lowest_store" in df.columns:
      stores.extend(df["source_category_listing_lowest_store"].tolist())
    if stores:
      print(f"Loaded store candidates from '{path.name}' ({len(df)} rows)")
      return stores
  return []


def extract_stores_from_d1(path: Path) -> list[str]:
  if not path.exists():
    return []
  df = pd.read_excel(path, dtype=str).fillna("")
  if df.empty:
    return []
  out = []
  for col in ("source_category_listing_lowest_store", "store", "Store_name"):
    if col in df.columns:
      out.extend(df[col].tolist())
  return out


def save_excel_safely(df: pd.DataFrame, target_path: Path) -> Path:
  target_path.parent.mkdir(parents=True, exist_ok=True)
  if target_path.exists():
    try:
      D3_BACKUP_FILE.parent.mkdir(parents=True, exist_ok=True)
      shutil.copy2(target_path, D3_BACKUP_FILE)
    except Exception:
      pass
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fallback = target_path.with_name(
        f"{target_path.stem}_unlocked_{ts}{target_path.suffix}"
    )
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path.name}' مفتوح. تم الحفظ في '{fallback.name}'.")
    return fallback


def build_dairy_d3_retailer_master() -> pd.DataFrame:
  existing_df = pd.DataFrame(columns=D3_COLUMNS)
  if D3_OUTPUT_FILE.exists():
    existing_df = pd.read_excel(D3_OUTPUT_FILE, dtype=str).fillna("")

  existing_by_name = {}
  max_id_num = 0
  for _, row in existing_df.iterrows():
    r_name = normalize_retailer_name(row.get("retailer_name", ""))
    if r_name:
      existing_by_name[r_name.lower()] = row.to_dict()
    m_id = re.search(r"(\d+)$", str(row.get("retailer_id", "")))
    if m_id:
      max_id_num = max(max_id_num, int(m_id.group(1)))

  raw_candidates = extract_stores_from_d2(D2_FILES)
  raw_candidates.extend(extract_stores_from_d1(D1_FILE))

  unique_chains = []
  seen_chains = set()
  for cand in raw_candidates:
    canon = normalize_retailer_name(cand)
    if not canon:
      continue
    key = canon.lower()
    if key not in seen_chains:
      seen_chains.add(key)
      unique_chains.append(canon)

  final_rows = []
  next_num = max_id_num + 1

  def clean_field(val, fallback=""):
    s = str(val or "").strip()
    return "" if s.lower() in {"", "nan", "none"} else s or fallback

  for chain in unique_chains:
    key = chain.lower()
    prev = existing_by_name.get(key, {})
    verified = VERIFIED_RETAILER_META.get(chain, {})

    retailer_id = clean_field(prev.get("retailer_id"))
    if not retailer_id:
      retailer_id = f"R{next_num:04d}"
      next_num += 1

    final_rows.append({
        "retailer_id": retailer_id,
        "retailer_name": chain,
        "retailer_group": clean_field(prev.get("retailer_group")),
        "retailer_type": clean_field(
            prev.get("retailer_type"), verified.get("retailer_type", "")
        ),
        "retailer_country": clean_field(
            prev.get("retailer_country"),
            verified.get("retailer_country", DEFAULT_COUNTRY),
        ),
        "retailer_website": clean_field(
            prev.get("retailer_website"), verified.get("retailer_website", "")
        ),
    })

  df_d3 = pd.DataFrame(final_rows, columns=D3_COLUMNS)
  saved_path = save_excel_safely(df_d3, D3_OUTPUT_FILE)
  print(f"Saved {len(df_d3)} unique retailers -> {saved_path}")
  return df_d3


if __name__ == "__main__":
  build_dairy_d3_retailer_master()



#===============================================
#===============================================
#===============================================
#===============================================

#D4

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D2_FILES = [
    OUTPUT_DIR / "fattuta_d2_dairy_eggs_stores_clean.xlsx",
    OUTPUT_DIR / "archive_d2" / "fattuta_d2_dairy_eggs_stores_p1_p26.xlsx",
    OUTPUT_DIR / "archive_d2" / "fattuta_d2_dairy_eggs_checkpoint.xlsx",
]
D1_FILE = OUTPUT_DIR / "fattuta_d1_dairy_eggs_merged_clean.xlsx"
D3_OUTPUT_FILE = OUTPUT_DIR / "dairy_d3_retailer_master.xlsx"
D3_BACKUP_FILE = OUTPUT_DIR / "backups_merge" / "dairy_d3_retailer_master_bak.xlsx"

DEFAULT_COUNTRY = "Egypt"

D3_COLUMNS = [
    "retailer_id",
    "retailer_name",
    "retailer_group",
    "retailer_type",
    "retailer_country",
    "retailer_website",
]

CHAIN_CANONICAL_MAP = {
    "carrefour": "Carrefour",
    "carrefour egypt": "Carrefour",
    "hyperone": "HyperOne",
    "hyper one": "HyperOne",
    "seoudi": "Seoudi Supermarket",
    "seoudi supermarket": "Seoudi Supermarket",
    "kazyon": "Kazyon",
    "zahran": "Zahran Market",
    "zahran market": "Zahran Market",
    "metro": "Metro Markets",
    "metro markets": "Metro Markets",
    "kheir zaman": "Kheir Zaman",
    "spinneys": "Spinneys",
    "fathalla": "Fathalla",
    "mahmoud elfar": "Mahmoud Elfar",
    "mahmoud": "Mahmoud Elfar",
    "panda": "Panda",
    "breadfast": "Breadfast",
    "rabbit": "Rabbit",
    "talabat mart": "talabat Mart",
    "el fergani": "El Fergany",
    "el fergany": "El Fergany",
    "amazon now": "Amazon Now",
    "gourmet": "Gourmet Egypt",
    "gourmet egypt": "Gourmet Egypt",
}

VERIFIED_RETAILER_META = {
    "Carrefour": {
        "retailer_type": "Hypermarket",
        "retailer_country": "Egypt",
        "retailer_website": "https://www.carrefouregypt.com",
    },
    "Breadfast": {
        "retailer_type": "Q-Commerce",
        "retailer_country": "Egypt",
        "retailer_website": "https://breadfast.com",
    },
    "Rabbit": {
        "retailer_type": "Q-Commerce",
        "retailer_country": "Egypt",
        "retailer_website": "https://rabbitmart.com",
    },
}


def normalize_retailer_name(raw_name: str) -> str:
  cleaned = re.sub(r"\s+", " ", str(raw_name or "")).strip()
  if not cleaned or cleaned.lower() in {"nan", "none", "history"}:
    return ""

  cleaned = cleaned.split("·")[0].strip()
  cleaned = re.sub(
      r"\s*\(history\)\s*$", "", cleaned, flags=re.IGNORECASE
  ).strip()
  cleaned = re.sub(
      r"\b(Cheapest|Lowest price|Price being updated|In stock|Out of stock)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  ).strip(" -·|")

  key = re.sub(r"[^a-z0-9\s]", " ", cleaned.lower())
  key = re.sub(r"\s+", " ", key).strip()
  if not key:
    return ""

  if key in CHAIN_CANONICAL_MAP:
    return CHAIN_CANONICAL_MAP[key]

  for k, canonical in CHAIN_CANONICAL_MAP.items():
    if re.search(r"\b" + re.escape(k) + r"\b", key):
      return canonical

  return cleaned


def extract_stores_from_d2(paths: list[Path]) -> list[str]:
  for path in paths:
    if not path.exists():
      continue
    df = pd.read_excel(path, dtype=str).fillna("")
    if df.empty:
      continue
    stores = []
    if "store" in df.columns:
      stores.extend(df["store"].tolist())
    if "source_category_listing_lowest_store" in df.columns:
      stores.extend(df["source_category_listing_lowest_store"].tolist())
    if stores:
      print(f"Loaded store candidates from '{path.name}' ({len(df)} rows)")
      return stores
  return []


def extract_stores_from_d1(path: Path) -> list[str]:
  if not path.exists():
    return []
  df = pd.read_excel(path, dtype=str).fillna("")
  if df.empty:
    return []
  out = []
  for col in ("source_category_listing_lowest_store", "store", "Store_name"):
    if col in df.columns:
      out.extend(df[col].tolist())
  return out


def save_excel_safely(df: pd.DataFrame, target_path: Path) -> Path:
  target_path.parent.mkdir(parents=True, exist_ok=True)
  if target_path.exists():
    try:
      D3_BACKUP_FILE.parent.mkdir(parents=True, exist_ok=True)
      shutil.copy2(target_path, D3_BACKUP_FILE)
    except Exception:
      pass
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fallback = target_path.with_name(
        f"{target_path.stem}_unlocked_{ts}{target_path.suffix}"
    )
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path.name}' مفتوح. تم الحفظ في '{fallback.name}'.")
    return fallback


def build_dairy_d3_retailer_master() -> pd.DataFrame:
  existing_df = pd.DataFrame(columns=D3_COLUMNS)
  if D3_OUTPUT_FILE.exists():
    existing_df = pd.read_excel(D3_OUTPUT_FILE, dtype=str).fillna("")

  existing_by_name = {}
  max_id_num = 0
  for _, row in existing_df.iterrows():
    r_name = normalize_retailer_name(row.get("retailer_name", ""))
    if r_name:
      existing_by_name[r_name.lower()] = row.to_dict()
    m_id = re.search(r"(\d+)$", str(row.get("retailer_id", "")))
    if m_id:
      max_id_num = max(max_id_num, int(m_id.group(1)))

  raw_candidates = extract_stores_from_d2(D2_FILES)
  raw_candidates.extend(extract_stores_from_d1(D1_FILE))

  unique_chains = []
  seen_chains = set()
  for cand in raw_candidates:
    canon = normalize_retailer_name(cand)
    if not canon:
      continue
    key = canon.lower()
    if key not in seen_chains:
      seen_chains.add(key)
      unique_chains.append(canon)

  final_rows = []
  next_num = max_id_num + 1

  def clean_field(val, fallback=""):
    s = str(val or "").strip()
    return "" if s.lower() in {"", "nan", "none"} else s or fallback

  for chain in unique_chains:
    key = chain.lower()
    prev = existing_by_name.get(key, {})
    verified = VERIFIED_RETAILER_META.get(chain, {})

    retailer_id = clean_field(prev.get("retailer_id"))
    if not retailer_id:
      retailer_id = f"R{next_num:04d}"
      next_num += 1

    final_rows.append({
        "retailer_id": retailer_id,
        "retailer_name": chain,
        "retailer_group": clean_field(prev.get("retailer_group")),
        "retailer_type": clean_field(
            prev.get("retailer_type"), verified.get("retailer_type", "")
        ),
        "retailer_country": clean_field(
            prev.get("retailer_country"),
            verified.get("retailer_country", DEFAULT_COUNTRY),
        ),
        "retailer_website": clean_field(
            prev.get("retailer_website"), verified.get("retailer_website", "")
        ),
    })

  df_d3 = pd.DataFrame(final_rows, columns=D3_COLUMNS)
  saved_path = save_excel_safely(df_d3, D3_OUTPUT_FILE)
  print(f"Saved {len(df_d3)} unique retailers -> {saved_path}")
  return df_d3


if __name__ == "__main__":
  build_dairy_d3_retailer_master()



#==================================================
#==================================================
#==================================================
#==================================================

#D4

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Dairy_cheeses_eggs")
D3_FILE = OUTPUT_DIR / "dairy_d3_retailer_master.xlsx"
D2_FILES = [
    OUTPUT_DIR / "fattuta_d2_dairy_eggs_stores_clean.xlsx",
    OUTPUT_DIR / "archive_d2" / "fattuta_d2_dairy_eggs_stores_p1_p26.xlsx",
    OUTPUT_DIR / "archive_d2" / "fattuta_d2_dairy_eggs_checkpoint.xlsx",
]
D4_OUTPUT_FILE = OUTPUT_DIR / "dairy_d4_digital_retailer_frame.xlsx"

CATEGORY_NAME = "Dairy & Eggs"
SALES_CHANNEL = "Online"
SELECTION_METHOD = "Source-based / Non-probability"
REFERENCE_DATE = datetime.now().strftime("%d/%m/%Y")

SOURCE_META = {
    "Fattuta": {
        "default_geo": "Egypt (Online price comparison)",
        "default_evidence": (
            "Fattuta Egypt Dairy & Eggs product store observations"
        ),
    }
}

D4_COLUMNS = [
    "frame_id",
    "retailer_id",
    "source_name",
    "retailer_name",
    "retailer_type",
    "sales_channel",
    "geographic_coverage",
    "coverage_evidence",
    "category_coverage",
    "frame_status",
    "selection_method",
    "exclusion_reason",
    "reference_date",
]

CHAIN_CANONICAL_MAP = {
    "carrefour": "Carrefour",
    "carrefour egypt": "Carrefour",
    "el fergani": "El Fergany",
    "el fergany": "El Fergany",
    "hyperone": "HyperOne",
    "hyper one": "HyperOne",
    "seoudi": "Seoudi Supermarket",
    "seoudi supermarket": "Seoudi Supermarket",
    "kazyon": "Kazyon",
    "zahran": "Zahran Market",
    "zahran market": "Zahran Market",
    "metro": "Metro Markets",
    "metro markets": "Metro Markets",
    "kheir zaman": "Kheir Zaman",
    "spinneys": "Spinneys",
    "fathalla": "Fathalla",
    "mahmoud elfar": "Mahmoud Elfar",
    "mahmoud": "Mahmoud Elfar",
    "panda": "Panda",
    "breadfast": "Breadfast",
    "rabbit": "Rabbit",
    "talabat mart": "talabat Mart",
    "amazon now": "Amazon Now",
    "gourmet": "Gourmet Egypt",
    "gourmet egypt": "Gourmet Egypt",
}

ELIGIBILITY_RULES = {}


def normalize_retailer_name(raw_name: str) -> str:
  cleaned = re.sub(r"\s+", " ", str(raw_name or "")).strip()
  if not cleaned or cleaned.lower() in {"nan", "none", "history"}:
    return ""

  cleaned = cleaned.split("·")[0].strip()
  cleaned = re.sub(
      r"\s*\(history\)\s*$", "", cleaned, flags=re.IGNORECASE
  ).strip()
  cleaned = re.sub(
      r"\b(Cheapest|Lowest price|Price being updated|In stock|Out of stock)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  ).strip(" -·|")

  key = re.sub(r"[^a-z0-9\s]", " ", cleaned.lower())
  key = re.sub(r"\s+", " ", key).strip()
  if not key:
    return ""

  if key in CHAIN_CANONICAL_MAP:
    return CHAIN_CANONICAL_MAP[key]

  for k, canonical in CHAIN_CANONICAL_MAP.items():
    if re.search(r"\b" + re.escape(k) + r"\b", key):
      return canonical

  return cleaned


def clean_field(val, fallback="") -> str:
  s = str(val or "").strip()
  return "" if s.lower() in {"", "nan", "none"} else s or fallback


def load_d3_lookup(d3_path: Path) -> dict[str, dict]:
  if not d3_path.exists():
    return {}
  df_d3 = pd.read_excel(d3_path, dtype=str).fillna("")
  lookup = {}
  for _, row in df_d3.iterrows():
    r_name = normalize_retailer_name(row.get("retailer_name", ""))
    if r_name:
      lookup[r_name.lower()] = {
          "retailer_id": clean_field(row.get("retailer_id")),
          "retailer_name": r_name,
          "retailer_type": clean_field(row.get("retailer_type")),
      }
  return lookup


def load_d2_observations(
    paths: list[Path], default_source: str = "Fattuta"
) -> tuple[list[tuple[str, str]], dict[str, dict[str, set[str]]]]:
  pairs = []
  counts_sets: dict[str, dict[str, set[str]]] = {}

  for path in paths:
    if not path.exists():
      continue
    df = pd.read_excel(path, dtype=str).fillna("")
    if df.empty or "store" not in df.columns:
      continue

    for _, row in df.iterrows():
      src = (
          clean_field(row.get("source_name"), default_source)
          if "source_name" in df.columns
          else default_source
      )
      st = normalize_retailer_name(row.get("store", ""))
      if not st:
        continue

      pairs.append((src, st))
      prod_key = clean_field(row.get("source_product_id")) or clean_field(
          row.get("product_url")
      )
      if prod_key:
        counts_sets.setdefault(src, {}).setdefault(st, set()).add(prod_key)

    print(f"Loaded observations from '{path.name}' ({len(df)} rows)")
    break

  return pairs, counts_sets


def save_excel_safely(df: pd.DataFrame, target_path: Path) -> Path:
  target_path.parent.mkdir(parents=True, exist_ok=True)
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fallback = target_path.with_name(
        f"{target_path.stem}_unlocked_{ts}{target_path.suffix}"
    )
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path.name}' مفتوح. تم الحفظ في '{fallback.name}'.")
    return fallback


def build_dairy_d4_frame() -> pd.DataFrame:
  d3_lookup = load_d3_lookup(D3_FILE)

  existing_df = pd.DataFrame(columns=D4_COLUMNS)
  if D4_OUTPUT_FILE.exists():
    existing_df = pd.read_excel(D4_OUTPUT_FILE, dtype=str).fillna("")

  existing_by_key = {}
  max_frame_num = 0
  for _, row in existing_df.iterrows():
    src = clean_field(row.get("source_name"))
    r_name = normalize_retailer_name(row.get("retailer_name", ""))
    if src and r_name:
      existing_by_key[(src.lower(), r_name.lower())] = row.to_dict()
    m_id = re.search(r"(\d+)$", clean_field(row.get("frame_id")))
    if m_id:
      max_frame_num = max(max_frame_num, int(m_id.group(1)))

  observed_pairs, counts_sets = load_d2_observations(D2_FILES, "Fattuta")

  unique_pairs = []
  seen_pairs = set()
  for src_name, st_name in observed_pairs:
    key = (src_name.lower(), st_name.lower())
    if key not in seen_pairs:
      seen_pairs.add(key)
      unique_pairs.append((src_name, st_name))

  rows_out = []
  next_frame_num = max_frame_num + 1

  for src_name, st_name in unique_pairs:
    key = (src_name.lower(), st_name.lower())
    prev = existing_by_key.get(key, {})
    d3_info = d3_lookup.get(st_name.lower(), {})
    src_cfg = SOURCE_META.get(src_name, {})

    frame_id = clean_field(prev.get("frame_id"))
    if not frame_id:
      frame_id = f"F{next_frame_num:04d}"
      next_frame_num += 1

    retailer_id = clean_field(
        prev.get("retailer_id"), d3_info.get("retailer_id", "")
    )
    retailer_type = clean_field(
        prev.get("retailer_type"), d3_info.get("retailer_type", "")
    )

    prod_count = len(counts_sets.get(src_name, {}).get(st_name, set()))
    base_evidence = src_cfg.get(
        "default_evidence", f"{src_name} {CATEGORY_NAME} store observations"
    )
    coverage_evidence = (
        f"{base_evidence}; listed products in {CATEGORY_NAME}: {prod_count}"
    )

    geographic_coverage = clean_field(
        prev.get("geographic_coverage"),
        src_cfg.get("default_geo", "Egypt (Online price comparison)"),
    )

    rule = ELIGIBILITY_RULES.get(st_name.lower(), {})
    frame_status = clean_field(
        prev.get("frame_status"), rule.get("frame_status", "Pending")
    )
    exclusion_reason = clean_field(prev.get("exclusion_reason"))
    if not exclusion_reason and frame_status == "Excluded":
      exclusion_reason = rule.get("exclusion_reason", "")

    rows_out.append({
        "frame_id": frame_id,
        "retailer_id": retailer_id,
        "source_name": src_name,
        "retailer_name": st_name,
        "retailer_type": retailer_type,
        "sales_channel": SALES_CHANNEL,
        "geographic_coverage": geographic_coverage,
        "coverage_evidence": coverage_evidence,
        "category_coverage": CATEGORY_NAME,
        "frame_status": frame_status,
        "selection_method": SELECTION_METHOD,
        "exclusion_reason": exclusion_reason,
        "reference_date": REFERENCE_DATE,
    })

  df_d4 = pd.DataFrame(rows_out, columns=D4_COLUMNS)
  saved_path = save_excel_safely(df_d4, D4_OUTPUT_FILE)
  print(f"Saved {len(df_d4)} frame records -> {saved_path}")
  return df_d4


if __name__ == "__main__":
  build_dairy_d4_frame()
