
#----------------------------------------FOODS------------------------------------
#----------------------------------meat-poultry-fish------------------------------

#D1 

from datetime import datetime
import os
import re
import time
from urllib.parse import urljoin
import bs4
import pandas as pd
import requests
import json
import os
import random
from playwright.sync_api import sync_playwright
import shutil


BASE_CATEGORY_URL = (
    "https://fattuta.com/eg/en/categories/meat-poultry-fish"
)
START_PAGE = 1
END_PAGE = 26

SOURCE_NAME = "Fattuta"
CATEGORY_NAME = "Meat, Poultry & Fish"

D1_OUTPUT_FILE = "FOOD_MEATD1.xlsx"
D1_CHECKPOINT_FILE = "FOOD_MEATD1_checkpoint.xlsx"

FETCH_PRODUCT_PAGE_FOR_BARCODE = False

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,"
        "image/webp,*/*;q=0.8"
    ),
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
    "Referer": "https://fattuta.com/eg/en/categories/meat-poultry-fish",
}

KNOWN_BRANDS = [
    "Al Watania",
    "Watania",
    "Koki",
    "Sadia",
    "Seara",
    "Al Marai",
    "Almarai",
    "Gourmet",
    "Abou Auf",
    "Halwani",
    "Halwani Bros",
    "Americana",
    "Tanta",
    "Nile",
    "Misr",
    "Farm Frites",
    "Carrefour",
    "HyperOne",
    "Seoudi",
    "Spinneys",
    "Metro",
    "Fathalla",
    "Kazyon",
    "Zahran",
    "El Fergany",
]

VERIFIED_MANUFACTURERS = {
    "Al Watania": "Al Watania Poultry",
    "Watania": "Al Watania Poultry",
    "Koki": "Cairo Poultry Group",
    "Sadia": "BRF S.A.",
    "Seara": "JBS / Seara",
    "Al Marai": "Almarai",
    "Almarai": "Almarai",
    "Halwani": "Halwani Bros",
    "Halwani Bros": "Halwani Bros",
    "Americana": "Americana Foods",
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
      r"(\d+(?:\.\d+)?\s*(?:kg|Kg|KG|g|gm|gms|gram|grams|L|Liter|Litres|ml|Ml))\b",
      name,
      re.IGNORECASE,
  )
  if not m:
    return "-"
  val = re.sub(r"\s+", " ", m.group(1)).strip()
  val = re.sub(r"\b(Liter|Litres)\b", "L", val, flags=re.IGNORECASE)
  val = re.sub(r"\b(gm|gms|gram|grams)\b", "g", val, flags=re.IGNORECASE)
  val = re.sub(r"\bKg\b", "kg", val, flags=re.IGNORECASE)
  val = re.sub(r"\bMl\b", "ml", val)
  return val


def extract_brand(name: str) -> str:
  lower_name = name.lower()
  for b in sorted(KNOWN_BRANDS, key=len, reverse=True):
    if re.search(r"\b" + re.escape(b.lower()) + r"\b", lower_name):
      if b.lower() == "watania":
        return "Al Watania"
      if b.lower() == "almarai":
        return "Al Marai"
      if b.lower() == "halwani":
        return "Halwani Bros"
      return b

  tokens = re.findall(r"[A-Za-z0-9\u0600-\u06FF&'\-]+", name)
  if not tokens:
    return ""
  first = tokens[0]
  if re.fullmatch(r"[\d.,]+", first) or first.lower() in {
      "fresh",
      "frozen",
      "minced",
      "whole",
      "boneless",
      "beef",
      "chicken",
      "fish",
      "shrimp",
      "tuna",
      "salmon",
      "fillet",
      "breast",
      "thigh",
  }:
    return ""
  return first


def extract_package(name: str, size: str) -> str:
  n = name.lower()
  if "vacuum" in n:
    return "Vacuum Pack"
  if "tray" in n:
    return "Tray / Pack"
  if "can" in n or "canned" in n:
    return "Can"
  if "frozen" in n:
    return "Frozen Pack"
  if "whole" in n and ("chicken" in n or "fish" in n or "duck" in n):
    return "Whole"
  if "bottle" in n:
    return "Bottle"
  if "pack" in n or "box" in n or "bag" in n:
    return "Pack"
  return "-"


def extract_variant(name: str, brand: str) -> str:
  cleaned = name
  if brand:
    cleaned = re.sub(
        r"\b" + re.escape(brand) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  for word in [
      "Fresh",
      "Frozen",
      "Chilled",
      "Boneless",
      "Skinless",
      "Whole",
      "Minced",
      "Fillet",
      "Steak",
      "Cube",
      "Cubes",
      "Strips",
      "Slices",
      "Breast",
      "Breasts",
      "Thigh",
      "Thighs",
      "Drumsticks",
      "Wings",
      "Liver",
      "Gizzards",
      "Beef",
      "Veal",
      "Lamb",
      "Mutton",
      "Chicken",
      "Poultry",
      "Turkey",
      "Duck",
      "Fish",
      "Shrimp",
      "Prawns",
      "Tuna",
      "Salmon",
      "Tilapia",
      "Mackerel",
      "Sardines",
      "Pack",
      "Tray",
      "Box",
      "Bag",
      "Can",
      "Canned",
      "in Oil",
      "in Brine",
      "in Water",
  ]:
    cleaned = re.sub(
        r"\b" + re.escape(word) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  cleaned = re.sub(
      r"\d+(?:\.\d+)?\s*(?:kg|g|gm|gms|gram|grams|L|Liter|Litres|ml)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  )
  cleaned = re.sub(r"\s+", " ", cleaned).strip(" -·/,")
  return cleaned if cleaned else "Standard / Regular"


def fetch_barcode_from_product_page(
    session: requests.Session, product_url: str
) -> str:
  if not product_url:
    return ""
  try:
    resp = session.get(product_url, headers=HEADERS, timeout=20)
    if "/check" in resp.url:
      return ""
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


def load_existing_d1_state(output_path: str) -> tuple[list[dict], set[str], int]:
  if not os.path.exists(output_path):
    return [], set(), 0

  df_existing = pd.read_excel(output_path)
  if df_existing.empty:
    return [], set(), 0

  existing_rows = []
  seen_keys = set()
  max_num = 0

  for _, row in df_existing.iterrows():
    rec = {col: row.get(col, "") for col in D1_COLUMNS}
    for col in D1_COLUMNS:
      if pd.isna(rec[col]):
        rec[col] = ""
    existing_rows.append(rec)

    pid = str(rec.get("source_product_id") or "").strip().lower()
    pname = str(rec.get("source_product_name") or "").strip().lower()
    pcat = str(rec.get("source_category") or "").strip().lower()
    if pid:
      seen_keys.add(f"id::{pid}")
    if pname and pcat:
      seen_keys.add(f"name_cat::{pname}::{pcat}")
    elif pname:
      seen_keys.add(f"name::{pname}")

    m_num = re.search(r"(\d+)$", str(rec.get("raw_record_id") or ""))
    if m_num:
      max_num = max(max_num, int(m_num.group(1)))

  return existing_rows, seen_keys, max_num


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(target_path)
    fallback = f"{base}_unlocked_{ts}{ext or '.xlsx'}"
    df.to_excel(fallback, index=False)
    print(
        f"[WARN] '{target_path}' is locked/open. Saved to '{fallback}' instead."
    )
    return fallback


def run_d1_meat_poultry_fish() -> pd.DataFrame:
  records, seen_keys, max_existing_num = load_existing_d1_state(D1_OUTPUT_FILE)
  counter = max_existing_num + 1
  collected_date = datetime.now().strftime("%d/%m/%Y")

  session = requests.Session()
  # زيارة صفحة القسم الرئيسية أولاً لتكوين كوكيز الجلسة بشكل طبيعي
  try:
    session.get(BASE_CATEGORY_URL, headers=HEADERS, timeout=20)
    time.sleep(2.0)
  except Exception:
    pass

  for page_num in range(START_PAGE, END_PAGE + 1):
    page_url = build_page_url(BASE_CATEGORY_URL, page_num)
    try:
      resp = session.get(page_url, headers=HEADERS, timeout=20)
      if "/check" in resp.url:
        raise requests.HTTPError(
            f"403 / Redirected to check page: {resp.url}", response=resp
        )
      resp.raise_for_status()
      soup = bs4.BeautifulSoup(resp.text, "html.parser")
      rows = soup.select("table tbody tr") or soup.select("table tr")[1:]

      page_added = 0
      for tr in rows:
        item = parse_listing_row(tr, page_url)
        if not item:
          continue

        pid_key = (
            f"id::{item['source_product_id'].lower()}"
            if item["source_product_id"]
            else ""
        )
        name_cat_key = (
            f"name_cat::{item['product_name'].lower()}::{CATEGORY_NAME.lower()}"
        )

        if (pid_key and pid_key in seen_keys) or (name_cat_key in seen_keys):
          continue

        if pid_key:
          seen_keys.add(pid_key)
        seen_keys.add(name_cat_key)

        name = item["product_name"]
        brand = extract_brand(name)
        size = extract_size(name)
        package_type = extract_package(name, size)
        variant = extract_variant(name, brand)
        manufacturer = VERIFIED_MANUFACTURERS.get(brand, "")
        barcode = (
            fetch_barcode_from_product_page(session, item["product_url"])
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
          time.sleep(1.0)

      print(
          f"[D1 {CATEGORY_NAME} Page {page_num}/{END_PAGE}] Added {page_added}"
          " products"
      )

      if page_num % 5 == 0 and records:
        ckpt_path = save_excel_safely(
            pd.DataFrame(records, columns=D1_COLUMNS), D1_CHECKPOINT_FILE
        )
        print(
            f"--- Checkpoint saved ({len(records)} total rows) -> {ckpt_path} ---"
        )

    except Exception as e:
      print(f"[D1 {CATEGORY_NAME} Page {page_num}/{END_PAGE}] ERR: {e}")
      if "403" in str(e) or "/check" in str(e):
        time.sleep(9.0)

    time.sleep(2.5)

  df_d1 = pd.DataFrame(records, columns=D1_COLUMNS)
  saved_file = save_excel_safely(df_d1, D1_OUTPUT_FILE)

  if os.path.exists(D1_CHECKPOINT_FILE):
    try:
      os.remove(D1_CHECKPOINT_FILE)
    except PermissionError:
      pass

  print(f"Done! Total rows in {saved_file}: {len(df_d1)}")
  return df_d1


if __name__ == "__main__":
  run_d1_meat_poultry_fish()




#===========================================================
#===========================================================
#===========================================================
#===========================================================
# D2 


BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/meat-poultry-fish"
START_PAGE = 1
END_PAGE = 26

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page_and_history"
D2_OUTPUT_FILE = "FOOD_MEATD2.xlsx"
D2_CHECKPOINT_FILE = "FOOD_MEATD2_checkpoint.xlsx"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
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


def parse_listing_row_meta(tr, page_url: str, page_num: int) -> dict | None:
  link = tr.select_one('a[href*="/product/"]') or tr.select_one("a[href]")
  if not link or not link.has_attr("href"):
    return None

  product_url = urljoin(page_url, link["href"])
  cells = [td.get_text(" ", strip=True) for td in tr.find_all("td")]

  listing_lowest_price = None
  listing_unit_price = None
  listing_lowest_store = ""

  for c in cells:
    low = c.lower()
    if "/ lit" in low or "/ kg" in low or "per lit" in low or "per kg" in low:
      if listing_unit_price is None:
        listing_unit_price = parse_float(c)
    elif "egp" in low:
      if listing_lowest_price is None:
        listing_lowest_price = parse_float(c)
      if "·" in c and not listing_lowest_store:
        listing_lowest_store = c.split("·")[0].strip()
    elif "·" in c and not listing_lowest_store:
      listing_lowest_store = c.split("·")[0].strip()

  return {
      "category_page": page_num,
      "product_url": product_url,
      "source_product_id": extract_product_id_from_url(product_url),
      "source_category_listing_lowest_price": listing_lowest_price,
      "source_category_listing_unit_price": listing_unit_price,
      "source_category_listing_lowest_store": listing_lowest_store,
  }


def collect_category_products(
    session: requests.Session, base_url: str, start_page: int, end_page: int
) -> list[dict]:
  seen_urls = set()
  items = []

  for page_num in range(start_page, end_page + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      resp = session.get(page_url, headers=HEADERS, timeout=20)
      if "/check" in resp.url:
        print(f"[Listing Page {page_num}/{end_page}] ERR: Redirected to /check ({resp.url})")
        time.sleep(2.5)
        continue
      resp.raise_for_status()
      soup = bs4.BeautifulSoup(resp.text, "html.parser")
      rows = soup.select("table tbody tr") or soup.select("table tr")[1:]

      page_count = 0
      for tr in rows:
        meta = parse_listing_row_meta(tr, page_url, page_num)
        if meta and meta["product_url"] not in seen_urls:
          seen_urls.add(meta["product_url"])
          items.append(meta)
          page_count += 1

      print(f"[Listing Page {page_num}/{end_page}] Found {page_count} products")
    except Exception as e:
      print(f"[Listing Page {page_num}/{end_page}] ERR: {e}")

    time.sleep(1.8)

  return items


def extract_history_from_tables_and_scripts(
    soup: bs4.BeautifulSoup,
    meta: dict,
    title: str,
    barcode: str,
    collected_date: str,
    obs_start_idx: int,
) -> list[dict]:
  hist_obs = []
  obs_counter = obs_start_idx

  # 1) استخراج السجل التاريخي من جداول التاريخ إن وُجدت في HTML
  for tbl in soup.select("table"):
    headers = [
        re.sub(r"\s+", " ", th.get_text(" ", strip=True).lower())
        for th in tbl.find_all("th")
    ]
    if any("day" in h or "date" in h for h in headers) and any(
        "price" in h for h in headers
    ):
      for tr in tbl.select("tbody tr") or tbl.select("tr")[1:]:
        tds = [
            re.sub(r"\s+", " ", td.get_text(" ", strip=True))
            for td in tr.find_all("td")
        ]
        if len(tds) < 2:
          continue
        date_or_day = tds[0]
        if "egp" in date_or_day.lower():
          continue
        hist_price = parse_float(tds[1]) if len(tds) >= 2 else None
        hist_store = tds[2] if len(tds) >= 3 else ""
        avg_or_unit = parse_float(tds[3]) if len(tds) >= 4 else None

        if hist_price is not None:
          hist_obs.append({
              "observation_id": f"OBS{obs_counter:06d}",
              "source_name": SOURCE_NAME,
              "source_product_id": meta["source_product_id"],
              "source_barcode": barcode,
              "product_name": title,
              "store": f"{hist_store} (History)" if hist_store else "History",
              "price_egp": hist_price,
              "unit_price_egp_litre": avg_or_unit,
              "availability": "",
              "last_updated_raw": date_or_day,
              "collected_at": collected_date,
              "category_page": meta["category_page"],
              "product_url": meta["product_url"],
              "collection_method": f"{COLLECTION_METHOD}_history",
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

  # 2) استخراج نقاط تاريخية مضمنة في JSON داخل السكربتات إن وُجدت ولم توجد في جدول
  if not hist_obs:
    for sc in soup.find_all("script"):
      sc_text = sc.string or sc.get_text() or ""
      if "history" not in sc_text.lower() and "price" not in sc_text.lower():
        continue
      for m in re.finditer(
          r'["\']?(?:date|day|timestamp)["\']?\s*[:=]\s*["\']([^"\']{6,30})["\'][^}{]{0,120}?["\']?(?:price|lowest_price|value)["\']?\s*[:=]\s*([\d.]+)',
          sc_text,
          re.IGNORECASE,
      ):
        dt_val = m.group(1).strip()
        pr_val = parse_float(m.group(2))
        if pr_val is not None:
          hist_obs.append({
              "observation_id": f"OBS{obs_counter:06d}",
              "source_name": SOURCE_NAME,
              "source_product_id": meta["source_product_id"],
              "source_barcode": barcode,
              "product_name": title,
              "store": "History",
              "price_egp": pr_val,
              "unit_price_egp_litre": None,
              "availability": "",
              "last_updated_raw": dt_val,
              "collected_at": collected_date,
              "category_page": meta["category_page"],
              "product_url": meta["product_url"],
              "collection_method": f"{COLLECTION_METHOD}_history",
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

  return hist_obs


def parse_product_page_observations(
    session: requests.Session, meta: dict, obs_start_idx: int, collected_date: str
) -> list[dict]:
  resp = session.get(meta["product_url"], headers=HEADERS, timeout=20)
  if "/check" in resp.url:
    raise RuntimeError(f"Redirected to /check: {resp.url}")
  resp.raise_for_status()
  soup = bs4.BeautifulSoup(resp.text, "html.parser")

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

    if any(k in next_line.lower() for k in ("litre", "liter", "kg", "g ")):
      unit_price_litre = parse_float(next_line)
      last_updated_raw = next_2
    else:
      last_updated_raw = next_line

    if "egp" in last_updated_raw.lower():
      continue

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

  history_obs = extract_history_from_tables_and_scripts(
      soup, meta, title, barcode, collected_date, obs_counter
  )
  observations.extend(history_obs)

  return observations


def run_d2() -> pd.DataFrame:
  with requests.Session() as session:
    products = collect_category_products(
        session, BASE_CATEGORY_URL, START_PAGE, END_PAGE
    )
    print(f"Total unique products for D2: {len(products)}")

    all_obs = []
    obs_counter = 1
    collected_date = datetime.now().strftime("%d/%m/%Y")
    total = len(products)

    for i, meta in enumerate(products, start=1):
      try:
        obs_list = parse_product_page_observations(
            session, meta, obs_counter, collected_date
        )
        all_obs.extend(obs_list)
        obs_counter += len(obs_list)
        print(
            f"[{i}/{total}] (P{meta['category_page']}) OK - {len(obs_list)} rows"
        )
      except Exception as e:
        print(
            f"[{i}/{total}] (P{meta['category_page']}) ERR -"
            f" {meta['product_url']}: {e}"
        )

      if i % 50 == 0 and all_obs:
        pd.DataFrame(all_obs, columns=D2_COLUMNS).to_excel(
            D2_CHECKPOINT_FILE, index=False
        )
        print(f"--- D2 Checkpoint saved ({len(all_obs)} rows) ---")

      time.sleep(1.8)

  df_d2 = pd.DataFrame(all_obs, columns=D2_COLUMNS)
  df_d2.to_excel(D2_OUTPUT_FILE, index=False)

  if os.path.exists(D2_CHECKPOINT_FILE):
    os.remove(D2_CHECKPOINT_FILE)

  print(f"D2 Done! Total rows: {len(df_d2)} -> {D2_OUTPUT_FILE}")
  return df_d2


if __name__ == "__main__":
  run_d2()



#============================keep D2=============================
#============================keep D2=============================


BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/meat-poultry-fish"
START_PAGE = 1
END_PAGE = 26

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "playwright_bs4_product_page_and_history"

D2_OUTPUT_FILE = "FOOD_MEATD2.xlsx"
D2_CHECKPOINT_FILE = "FOOD_MEATD2_checkpoint.xlsx"

USER_DATA_DIR = "pw_profile_fattuta"
HEADLESS = False
USE_CHROME_CHANNEL = True

MIN_DELAY = 3.5
MAX_DELAY = 6.0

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
  if not m:
    return None
  try:
    return float(m.group(1).replace(",", ""))
  except ValueError:
    return None


def extract_product_id_from_url(url: str) -> str:
  clean = (url or "").split("?")[0].rstrip("/")
  slug = clean.split("/")[-1] if clean else ""
  m = re.search(r"-([a-zA-Z0-9]+)$", slug)
  return m.group(1) if m else ""


def is_challenge_page(page) -> bool:
  current_url = page.url or ""
  try:
    title_low = (page.title() or "").lower()
  except Exception:
    title_low = ""
  return "/check" in current_url or "just a moment" in title_low


def wait_if_check_page(page, timeout_sec: int = 90) -> bool:
  deadline = time.time() + timeout_sec
  notified = False
  while is_challenge_page(page) and time.time() < deadline:
    if not notified:
      print(
          "  [!] صفحة التحقق ظهرت — عدّي التحقق في نافذة المتصفح وهيكمل"
          " تلقائي..."
      )
      notified = True
    time.sleep(1.5)
  if not is_challenge_page(page):
    try:
      page.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
      pass
    return True
  return False


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(target_path)
    ext = (ext or ".xlsx").lower()
    fallback = f"{base}_unlocked_{ts}{ext}"
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path}' مفتوح. تم الحفظ في '{fallback}'.")
    return fallback


def load_existing_state() -> tuple[list[dict], set[str], set[str]]:
  source_path = None
  if os.path.exists(D2_CHECKPOINT_FILE):
    source_path = D2_CHECKPOINT_FILE
  elif os.path.exists(D2_OUTPUT_FILE):
    source_path = D2_OUTPUT_FILE

  if not source_path:
    return [], set(), set()

  df = pd.read_excel(source_path)
  if df.empty:
    return [], set(), set()

  rows = []
  done_urls = set()
  done_pids = set()

  for _, r in df.iterrows():
    rec = {
        col: ("" if pd.isna(r.get(col)) else r.get(col)) for col in D2_COLUMNS
    }
    if "egp" in str(rec.get("last_updated_raw", "")).lower():
      continue
    rows.append(rec)

    u = str(rec.get("product_url") or "").strip()
    pid = str(rec.get("source_product_id") or "").strip().lower()
    if u:
      done_urls.add(u)
    if pid:
      done_pids.add(pid)

  for idx, rec in enumerate(rows, start=1):
    rec["observation_id"] = f"OBS{idx:06d}"

  print(
      f"Loaded {len(rows)} existing clean rows from '{source_path}' "
      f"({len(done_urls)} products already collected)."
  )
  return rows, done_urls, done_pids


def extract_listing_meta(container, page_url: str, page_num: int) -> dict | None:
  link = container.select_one('a[href*="/product/"]')
  if not link or not link.has_attr("href"):
    return None

  product_url = urljoin(page_url, link["href"].strip())
  if "/product/" not in product_url:
    return None

  full_text = re.sub(r"\s+", " ", container.get_text(" | ", strip=True))
  parts = [p.strip() for p in full_text.split("|") if p.strip()]

  lowest_price = None
  unit_price = None
  lowest_store = ""

  for p in parts:
    low = p.lower()
    if any(
        k in low
        for k in ("/ kg", "/kg", "/ l", "/l", "/ lit", "per kg", "per lit")
    ):
      val = parse_float(p)
      if val is not None and unit_price is None:
        unit_price = val
    elif "egp" in low:
      val = parse_float(p)
      if val is not None and lowest_price is None:
        lowest_price = val
      if "·" in p and not lowest_store:
        st = p.split("·")[0].strip()
        if st and "egp" not in st.lower():
          lowest_store = st

  if not lowest_store:
    for p in parts:
      if "·" in p:
        st = p.split("·")[0].strip()
        if st and "egp" not in st.lower() and len(st) < 40:
          lowest_store = st
          break

  return {
      "category_page": page_num,
      "product_url": product_url,
      "source_product_id": extract_product_id_from_url(product_url),
      "source_category_listing_lowest_price": lowest_price,
      "source_category_listing_unit_price": unit_price,
      "source_category_listing_lowest_store": lowest_store,
  }


def collect_category_products(
    page, base_url: str, start_page: int, end_page: int
) -> list[dict]:
  seen_urls = set()
  items = []

  for page_num in range(start_page, end_page + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      page.goto(page_url, wait_until="domcontentloaded", timeout=35000)
      if not wait_if_check_page(page, timeout_sec=90):
        print(f"[Listing Page {page_num}/{end_page}] ERR: Still on challenge")
        continue

      try:
        page.wait_for_selector('a[href*="/product/"]', timeout=10000)
      except Exception:
        pass

      soup = bs4.BeautifulSoup(page.content(), "html.parser")
      page_count = 0

      for tr in soup.select("table tr"):
        meta = extract_listing_meta(tr, page_url, page_num)
        if meta and meta["product_url"] not in seen_urls:
          seen_urls.add(meta["product_url"])
          items.append(meta)
          page_count += 1

      for a in soup.select('a[href*="/product/"]'):
        p_url = urljoin(page_url, a["href"].strip())
        if "/product/" not in p_url or p_url in seen_urls:
          continue
        parent = a.find_parent(["tr", "article", "li", "div"]) or a
        meta = extract_listing_meta(parent, page_url, page_num)
        if meta:
          seen_urls.add(p_url)
          items.append(meta)
          page_count += 1

      print(f"[Listing Page {page_num}/{end_page}] Found {page_count} products")
    except Exception as e:
      print(f"[Listing Page {page_num}/{end_page}] ERR: {e}")

    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

  return items


def extract_title_and_barcode(soup: bs4.BeautifulSoup) -> tuple[str, str]:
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

  return title, barcode


def extract_current_store_rows(
    lines: list[str],
    meta: dict,
    title: str,
    barcode: str,
    collected_date: str,
) -> list[dict]:
  rows_out = []
  price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)\s*·?$")

  for idx, line in enumerate(lines):
    m = price_pattern.match(line)
    if not m:
      continue

    store = m.group(1).strip()
    price_egp = float(m.group(2).replace(",", ""))
    next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
    next_2 = lines[idx + 2] if idx + 2 < len(lines) else ""

    unit_price = None
    if any(
        k in next_line.lower() for k in ("litre", "liter", "kg", "g ", "unit")
    ):
      unit_price = parse_float(next_line)
      last_updated_raw = next_2
    else:
      last_updated_raw = next_line

    if "egp" in last_updated_raw.lower():
      continue

    window_text = " ".join(
        lines[max(0, idx - 2) : min(len(lines), idx + 5)]
    ).lower()
    availability = ""
    if "out of stock" in window_text:
      availability = "Out of stock"
    elif "in stock" in window_text:
      availability = "In stock"

    rows_out.append({
        "source_name": SOURCE_NAME,
        "source_product_id": meta["source_product_id"],
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_price,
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

  return rows_out


def extract_history_rows(
    soup: bs4.BeautifulSoup,
    meta: dict,
    title: str,
    barcode: str,
    collected_date: str,
) -> list[dict]:
  history_rows = []
  for tbl in soup.select("table"):
    headers = [
        re.sub(r"\s+", " ", th.get_text(" ", strip=True).lower())
        for th in tbl.find_all("th")
    ]
    if any("day" in h or "date" in h for h in headers) and any(
        "price" in h for h in headers
    ):
      for tr in tbl.select("tbody tr") or tbl.select("tr")[1:]:
        tds = [
            re.sub(r"\s+", " ", td.get_text(" ", strip=True))
            for td in tr.find_all("td")
        ]
        if len(tds) < 2:
          continue
        day_str = tds[0]
        if "egp" in day_str.lower():
          continue
        lowest_price = parse_float(tds[1]) if len(tds) >= 2 else None
        hist_store = tds[2] if len(tds) >= 3 else ""
        avg_price = parse_float(tds[3]) if len(tds) >= 4 else None

        if lowest_price is not None:
          history_rows.append({
              "source_name": SOURCE_NAME,
              "source_product_id": meta["source_product_id"],
              "source_barcode": barcode,
              "product_name": title,
              "store": f"{hist_store} (History)" if hist_store else "History",
              "price_egp": lowest_price,
              "unit_price_egp_litre": avg_price,
              "availability": "",
              "last_updated_raw": day_str,
              "collected_at": collected_date,
              "category_page": meta["category_page"],
              "product_url": meta["product_url"],
              "collection_method": f"{COLLECTION_METHOD}_history",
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
  return history_rows


def parse_product_page_all(
    page, meta: dict, collected_date: str
) -> list[dict]:
  page.goto(meta["product_url"], wait_until="domcontentloaded", timeout=35000)
  if not wait_if_check_page(page, timeout_sec=90):
    raise RuntimeError(f"Blocked on challenge page: {page.url}")

  try:
    btn = page.get_by_text("Show the numbers as a table", exact=False)
    if btn.count() > 0:
      btn.first.click(timeout=3000)
      time.sleep(0.5)
  except Exception:
    pass

  soup = bs4.BeautifulSoup(page.content(), "html.parser")
  lines = [
      line.strip() for line in soup.get_text("\n").splitlines() if line.strip()
  ]

  title, barcode = extract_title_and_barcode(soup)
  current_obs = extract_current_store_rows(
      lines, meta, title, barcode, collected_date
  )
  history_obs = extract_history_rows(soup, meta, title, barcode, collected_date)
  return current_obs + history_obs


def open_browser_context(p):
  common_kwargs = {
      "user_data_dir": USER_DATA_DIR,
      "headless": HEADLESS,
      "viewport": {"width": 1366, "height": 800},
      "locale": "en-US",
  }
  if USE_CHROME_CHANNEL:
    try:
      return p.chromium.launch_persistent_context(
          channel="chrome", **common_kwargs
      )
    except Exception:
      pass
  return p.chromium.launch_persistent_context(**common_kwargs)


def run_resume_d2() -> pd.DataFrame:
  collected_date = datetime.now().strftime("%d/%m/%Y")
  all_obs, done_urls, done_pids = load_existing_state()
  obs_counter = len(all_obs) + 1

  try:
    with sync_playwright() as p:
      context = open_browser_context(p)
      page = context.pages[0] if context.pages else context.new_page()

      page.goto(BASE_CATEGORY_URL, wait_until="domcontentloaded", timeout=35000)
      wait_if_check_page(page, timeout_sec=90)
      time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

      all_products = collect_category_products(
          page, BASE_CATEGORY_URL, START_PAGE, END_PAGE
      )
      remaining = [
          m
          for m in all_products
          if m["product_url"] not in done_urls
          and (
              not m["source_product_id"]
              or m["source_product_id"].lower() not in done_pids
          )
      ]
      print(
          f"Total category products: {len(all_products)} | Already done:"
          f" {len(all_products) - len(remaining)} | Remaining: {len(remaining)}"
      )

      total = len(remaining)
      for i, meta in enumerate(remaining, start=1):
        try:
          obs_list = parse_product_page_all(page, meta, collected_date)
          for item in obs_list:
            item["observation_id"] = f"OBS{obs_counter:06d}"
            all_obs.append(item)
            obs_counter += 1

          print(
              f"[{i}/{total}] (P{meta['category_page']}) OK - {len(obs_list)}"
              f" rows | total_obs={len(all_obs)}"
          )
        except Exception as e:
          print(
              f"[{i}/{total}] (P{meta['category_page']}) ERR -"
              f" {meta['product_url']}: {e}"
          )

        if i % 25 == 0 and all_obs:
          df_ckpt = pd.DataFrame(all_obs, columns=D2_COLUMNS)
          ckpt_path = save_excel_safely(df_ckpt, D2_CHECKPOINT_FILE)
          print(
              f"--- Checkpoint saved ({len(all_obs)} rows) -> {ckpt_path} ---"
          )

        time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

      context.close()

  except KeyboardInterrupt:
    print("\n[STOPPED BY USER] جاري حفظ البيانات المجمعة حتى الآن...")

  df_final = pd.DataFrame(all_obs, columns=D2_COLUMNS)
  saved_path = save_excel_safely(df_final, D2_OUTPUT_FILE)
  print(f"Done! Total rows: {len(df_final)} -> {saved_path}")
  return df_final


if __name__ == "__main__":
  run_resume_d2()


#====================================================
#====================================================
#====================================================
#====================================================


BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/meat-poultry-fish"
START_PAGE = 1
END_PAGE = 26

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "playwright_bs4_product_page_and_history"

D2_OUTPUT_FILE = "FOOD_MEATD2.xlsx"
D2_CHECKPOINT_FILE = "FOOD_MEATD2_checkpoint.xlsx"

USER_DATA_DIR = "pw_profile_fattuta_v2"
HEADLESS = False
USE_CHROME_CHANNEL = True

MIN_DELAY = 3.5
MAX_DELAY = 6.0
CHALLENGE_WAIT_SEC = 15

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
  if not m:
    return None
  try:
    return float(m.group(1).replace(",", ""))
  except ValueError:
    return None


def extract_product_id_from_url(url: str) -> str:
  clean = (url or "").split("?")[0].rstrip("/")
  slug = clean.split("/")[-1] if clean else ""
  m = re.search(r"-([a-zA-Z0-9]+)$", slug)
  return m.group(1) if m else ""


def is_challenge_page(page) -> bool:
  current_url = (page.url or "").lower()
  try:
    title_low = (page.title() or "").lower()
    body_low = (page.inner_text("body") or "").lower()
  except Exception:
    title_low = ""
    body_low = ""
  return (
      "/check" in current_url
      or "just a moment" in title_low
      or "verifying you are human" in body_low
      or "stuck looping" in body_low
  )


def wait_if_check_page(page, timeout_sec: int = CHALLENGE_WAIT_SEC) -> bool:
  deadline = time.time() + timeout_sec
  while is_challenge_page(page) and time.time() < deadline:
    time.sleep(1.5)
  if not is_challenge_page(page):
    try:
      page.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
      pass
    return True
  return False


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(target_path)
    ext = (ext or ".xlsx").lower()
    fallback = f"{base}_unlocked_{ts}{ext}"
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path}' مفتوح. تم الحفظ في '{fallback}'.")
    return fallback


def load_existing_state() -> tuple[list[dict], set[str], set[str]]:
  source_path = None
  if os.path.exists(D2_CHECKPOINT_FILE):
    source_path = D2_CHECKPOINT_FILE
  elif os.path.exists(D2_OUTPUT_FILE):
    source_path = D2_OUTPUT_FILE

  if not source_path:
    return [], set(), set()

  df = pd.read_excel(source_path)
  if df.empty:
    return [], set(), set()

  rows = []
  done_urls = set()
  done_pids = set()

  for _, r in df.iterrows():
    rec = {
        col: ("" if pd.isna(r.get(col)) else r.get(col)) for col in D2_COLUMNS
    }
    if "egp" in str(rec.get("last_updated_raw", "")).lower():
      continue
    rows.append(rec)

    u = str(rec.get("product_url") or "").strip()
    pid = str(rec.get("source_product_id") or "").strip().lower()
    if u:
      done_urls.add(u)
    if pid:
      done_pids.add(pid)

  for idx, rec in enumerate(rows, start=1):
    rec["observation_id"] = f"OBS{idx:06d}"

  print(
      f"Loaded {len(rows)} existing clean rows from '{source_path}' "
      f"({len(done_urls)} products already collected)."
  )
  return rows, done_urls, done_pids


def extract_listing_meta(container, page_url: str, page_num: int) -> dict | None:
  link = container.select_one('a[href*="/product/"]')
  if not link or not link.has_attr("href"):
    return None

  product_url = urljoin(page_url, link["href"].strip())
  if "/product/" not in product_url:
    return None

  full_text = re.sub(r"\s+", " ", container.get_text(" | ", strip=True))
  parts = [p.strip() for p in full_text.split("|") if p.strip()]

  lowest_price = None
  unit_price = None
  lowest_store = ""

  for p in parts:
    low = p.lower()
    if any(
        k in low
        for k in ("/ kg", "/kg", "/ l", "/l", "/ lit", "per kg", "per lit")
    ):
      val = parse_float(p)
      if val is not None and unit_price is None:
        unit_price = val
    elif "egp" in low:
      val = parse_float(p)
      if val is not None and lowest_price is None:
        lowest_price = val
      if "·" in p and not lowest_store:
        st = p.split("·")[0].strip()
        if st and "egp" not in st.lower():
          lowest_store = st

  if not lowest_store:
    for p in parts:
      if "·" in p:
        st = p.split("·")[0].strip()
        if st and "egp" not in st.lower() and len(st) < 40:
          lowest_store = st
          break

  return {
      "category_page": page_num,
      "product_url": product_url,
      "source_product_id": extract_product_id_from_url(product_url),
      "source_category_listing_lowest_price": lowest_price,
      "source_category_listing_unit_price": unit_price,
      "source_category_listing_lowest_store": lowest_store,
  }


def collect_category_products(
    page, base_url: str, start_page: int, end_page: int
) -> list[dict]:
  seen_urls = set()
  items = []
  blocked_streak = 0

  for page_num in range(start_page, end_page + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      page.goto(page_url, wait_until="domcontentloaded", timeout=35000)
      if not wait_if_check_page(page, timeout_sec=CHALLENGE_WAIT_SEC):
        blocked_streak += 1
        print(
            f"[Listing Page {page_num}/{end_page}] Challenge loop (streak={blocked_streak})"
        )
        if blocked_streak >= 3:
          print("[STOP] Challenge loop مستمر على صفحات الفئة — الأفضل التوقف مؤقتاً.")
          break
        time.sleep(4.0)
        continue

      blocked_streak = 0
      try:
        page.wait_for_selector('a[href*="/product/"]', timeout=10000)
      except Exception:
        pass

      soup = bs4.BeautifulSoup(page.content(), "html.parser")
      page_count = 0

      for tr in soup.select("table tr"):
        meta = extract_listing_meta(tr, page_url, page_num)
        if meta and meta["product_url"] not in seen_urls:
          seen_urls.add(meta["product_url"])
          items.append(meta)
          page_count += 1

      for a in soup.select('a[href*="/product/"]'):
        p_url = urljoin(page_url, a["href"].strip())
        if "/product/" not in p_url or p_url in seen_urls:
          continue
        parent = a.find_parent(["tr", "article", "li", "div"]) or a
        meta = extract_listing_meta(parent, page_url, page_num)
        if meta:
          seen_urls.add(p_url)
          items.append(meta)
          page_count += 1

      print(f"[Listing Page {page_num}/{end_page}] Found {page_count} products")
    except Exception as e:
      print(f"[Listing Page {page_num}/{end_page}] ERR: {e}")

    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

  return items


def extract_title_and_barcode(soup: bs4.BeautifulSoup) -> tuple[str, str]:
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

  return title, barcode


def extract_current_store_rows(
    lines: list[str],
    meta: dict,
    title: str,
    barcode: str,
    collected_date: str,
) -> list[dict]:
  rows_out = []
  price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)\s*·?$")

  for idx, line in enumerate(lines):
    m = price_pattern.match(line)
    if not m:
      continue

    store = m.group(1).strip()
    price_egp = float(m.group(2).replace(",", ""))
    next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
    next_2 = lines[idx + 2] if idx + 2 < len(lines) else ""

    unit_price = None
    if any(
        k in next_line.lower() for k in ("litre", "liter", "kg", "g ", "unit")
    ):
      unit_price = parse_float(next_line)
      last_updated_raw = next_2
    else:
      last_updated_raw = next_line

    if "egp" in last_updated_raw.lower():
      continue

    window_text = " ".join(
        lines[max(0, idx - 2) : min(len(lines), idx + 5)]
    ).lower()
    availability = ""
    if "out of stock" in window_text:
      availability = "Out of stock"
    elif "in stock" in window_text:
      availability = "In stock"

    rows_out.append({
        "source_name": SOURCE_NAME,
        "source_product_id": meta["source_product_id"],
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_price,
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

  return rows_out


def extract_history_rows(
    soup: bs4.BeautifulSoup,
    meta: dict,
    title: str,
    barcode: str,
    collected_date: str,
) -> list[dict]:
  history_rows = []
  for tbl in soup.select("table"):
    headers = [
        re.sub(r"\s+", " ", th.get_text(" ", strip=True).lower())
        for th in tbl.find_all("th")
    ]
    if any("day" in h or "date" in h for h in headers) and any(
        "price" in h for h in headers
    ):
      for tr in tbl.select("tbody tr") or tbl.select("tr")[1:]:
        tds = [
            re.sub(r"\s+", " ", td.get_text(" ", strip=True))
            for td in tr.find_all("td")
        ]
        if len(tds) < 2:
          continue
        day_str = tds[0]
        if "egp" in day_str.lower():
          continue
        lowest_price = parse_float(tds[1]) if len(tds) >= 2 else None
        hist_store = tds[2] if len(tds) >= 3 else ""
        avg_price = parse_float(tds[3]) if len(tds) >= 4 else None

        if lowest_price is not None:
          history_rows.append({
              "source_name": SOURCE_NAME,
              "source_product_id": meta["source_product_id"],
              "source_barcode": barcode,
              "product_name": title,
              "store": f"{hist_store} (History)" if hist_store else "History",
              "price_egp": lowest_price,
              "unit_price_egp_litre": avg_price,
              "availability": "",
              "last_updated_raw": day_str,
              "collected_at": collected_date,
              "category_page": meta["category_page"],
              "product_url": meta["product_url"],
              "collection_method": f"{COLLECTION_METHOD}_history",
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
  return history_rows


def parse_product_page_all(
    page, meta: dict, collected_date: str
) -> list[dict]:
  page.goto(meta["product_url"], wait_until="domcontentloaded", timeout=35000)
  if not wait_if_check_page(page, timeout_sec=CHALLENGE_WAIT_SEC):
    raise RuntimeError("Challenge loop on product page")

  try:
    btn = page.get_by_text("Show the numbers as a table", exact=False)
    if btn.count() > 0:
      btn.first.click(timeout=3000)
      time.sleep(0.5)
  except Exception:
    pass

  soup = bs4.BeautifulSoup(page.content(), "html.parser")
  lines = [
      line.strip() for line in soup.get_text("\n").splitlines() if line.strip()
  ]

  title, barcode = extract_title_and_barcode(soup)
  current_obs = extract_current_store_rows(
      lines, meta, title, barcode, collected_date
  )
  history_obs = extract_history_rows(soup, meta, title, barcode, collected_date)
  return current_obs + history_obs


def open_browser_context(p):
  common_kwargs = {
      "user_data_dir": USER_DATA_DIR,
      "headless": HEADLESS,
      "viewport": {"width": 1366, "height": 800},
      "locale": "en-US",
  }
  if USE_CHROME_CHANNEL:
    try:
      return p.chromium.launch_persistent_context(
          channel="chrome", **common_kwargs
      )
    except Exception:
      pass
  return p.chromium.launch_persistent_context(**common_kwargs)


def run_resume_d2() -> pd.DataFrame:
  collected_date = datetime.now().strftime("%d/%m/%Y")
  all_obs, done_urls, done_pids = load_existing_state()
  obs_counter = len(all_obs) + 1
  challenge_streak = 0

  try:
    with sync_playwright() as p:
      context = open_browser_context(p)
      page = context.pages[0] if context.pages else context.new_page()

      page.goto(BASE_CATEGORY_URL, wait_until="domcontentloaded", timeout=35000)
      wait_if_check_page(page, timeout_sec=CHALLENGE_WAIT_SEC)
      time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

      all_products = collect_category_products(
          page, BASE_CATEGORY_URL, START_PAGE, END_PAGE
      )
      remaining = [
          m
          for m in all_products
          if m["product_url"] not in done_urls
          and (
              not m["source_product_id"]
              or m["source_product_id"].lower() not in done_pids
          )
      ]
      print(
          f"Total category products: {len(all_products)} | Already done:"
          f" {len(all_products) - len(remaining)} | Remaining: {len(remaining)}"
      )

      total = len(remaining)
      for i, meta in enumerate(remaining, start=1):
        try:
          obs_list = parse_product_page_all(page, meta, collected_date)
          challenge_streak = 0
          for item in obs_list:
            item["observation_id"] = f"OBS{obs_counter:06d}"
            all_obs.append(item)
            obs_counter += 1

          print(
              f"[{i}/{total}] (P{meta['category_page']}) OK - {len(obs_list)}"
              f" rows | total_obs={len(all_obs)}"
          )
        except Exception as e:
          msg = str(e)
          if "Challenge loop" in msg:
            challenge_streak += 1
            print(
                f"[{i}/{total}] (P{meta['category_page']}) SKIP (challenge"
                f" loop #{challenge_streak})"
            )
            if challenge_streak >= 5:
              print(
                  "[STOP] Cloudflare في وضع loop"
                  " بياناتك بأمان."
              )
              break
          else:
            print(
                f"[{i}/{total}] (P{meta['category_page']}) ERR -"
                f" {meta['product_url']}: {e}"
            )

        if i % 25 == 0 and all_obs:
          df_ckpt = pd.DataFrame(all_obs, columns=D2_COLUMNS)
          ckpt_path = save_excel_safely(df_ckpt, D2_CHECKPOINT_FILE)
          print(
              f"--- Checkpoint saved ({len(all_obs)} rows) -> {ckpt_path} ---"
          )

        time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

      context.close()

  except KeyboardInterrupt:
    print("\n[STOPPED BY USER] ..")

  df_final = pd.DataFrame(all_obs, columns=D2_COLUMNS)
  saved_path = save_excel_safely(df_final, D2_OUTPUT_FILE)
  print(f"Done! Total rows: {len(df_final)} -> {saved_path}")
  return df_final


if __name__ == "__main__":
  run_resume_d2()



#==============================================================
#==============================================================
#==============================================================
#==============================================================


D1_MASTER_FILE = "FOOD_MEATD1.xlsx"
D2_OUTPUT_FILE = "FOOD_MEATD2.xlsx"
D2_CHECKPOINT_FILE = "FOOD_MEATD2_checkpoint.xlsx"

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page_and_history"

MIN_DELAY = 2.0
MAX_DELAY = 3.8
SAVE_EVERY_N = 15

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
    "Referer": "https://fattuta.com/eg/en/categories/meat-poultry-fish",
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
    m = re.search(r"([\d,.]+)", str(text or ""))
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", ""))
    except ValueError:
        return None


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
    try:
        df.to_excel(target_path, index=False)
        return target_path
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        base, ext = os.path.splitext(target_path)
        fallback = f"{base}_unlocked_{ts}{ext or '.xlsx'}"
        df.to_excel(fallback, index=False)
        print(f"[WARN] '{target_path}''{fallback}'.")
        return fallback


def load_existing_d2() -> tuple[list[dict], set[str], set[str]]:
    if not os.path.exists(D2_OUTPUT_FILE):
        return [], set(), set()

    df = pd.read_excel(D2_OUTPUT_FILE)
    if df.empty:
        return [], set(), set()

    rows = []
    done_pids = set()
    done_urls = set()

    for _, r in df.iterrows():
        rec = {col: ("" if pd.isna(r.get(col)) else r.get(col)) for col in D2_COLUMNS}
        if "egp" in str(rec.get("last_updated_raw", "")).lower():
            continue
        rows.append(rec)

        pid = str(rec.get("source_product_id") or "").strip().lower()
        u = str(rec.get("product_url") or "").strip()
        if pid and pid != "nan":
            done_pids.add(pid)
        if u and u != "nan":
            done_urls.add(u)

    for idx, rec in enumerate(rows, start=1):
        rec["observation_id"] = f"OBS{idx:06d}"

    print(f"Loaded {len(rows)} clean rows from '{D2_OUTPUT_FILE}' ({len(done_pids)} products done).")
    return rows, done_pids, done_urls


def load_remaining_from_d1(done_pids: set[str], done_urls: set[str]) -> list[dict]:
    if not os.path.exists(D1_MASTER_FILE):
        raise FileNotFoundError(f"ملف '{D1_MASTER_FILE}' غير موجود.")

    df_d1 = pd.read_excel(D1_MASTER_FILE)
    remaining = []
    seen = set()

    for _, r in df_d1.iterrows():
        pid = str(r.get("source_product_id") or "").strip()
        pname = str(r.get("source_product_name") or "").strip()
        p_url = str(r.get("product_url") or "").strip()

        if (not pid or pid.lower() == "nan") and (not p_url or p_url.lower() == "nan"):
            continue

        if not p_url or p_url.lower() == "nan":
            slug = re.sub(r"[^a-z0-9]+", "-", pname.lower()).strip("-")
            p_url = (
                f"https://fattuta.com/eg/en/product/{slug}-{pid.lower()}"
                if slug and slug != "nan"
                else f"https://fattuta.com/eg/en/product/{pid.lower()}"
            )

        pid_low = pid.lower()
        if pid_low in done_pids or p_url in done_urls:
            continue

        key = pid_low if pid_low and pid_low != "nan" else p_url
        if key in seen:
            continue
        seen.add(key)

        cat_page = r.get("category_page")
        try:
            cat_page = int(cat_page) if pd.notna(cat_page) else 14
        except Exception:
            cat_page = 14

        remaining.append({
            "category_page": cat_page,
            "product_url": p_url,
            "source_product_id": pid,
            "source_category_listing_lowest_price": None,
            "source_category_listing_unit_price": None,
            "source_category_listing_lowest_store": "",
        })

    return remaining


def extract_history_rows(soup: bs4.BeautifulSoup, meta: dict, title: str, barcode: str, collected_date: str) -> list[dict]:
    hist = []
    for tbl in soup.select("table"):
        headers = [re.sub(r"\s+", " ", th.get_text(" ", strip=True).lower()) for th in tbl.find_all("th")]
        if any("day" in h or "date" in h for h in headers) and any("price" in h for h in headers):
            for tr in tbl.select("tbody tr") or tbl.select("tr")[1:]:
                tds = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all("td")]
                if len(tds) < 2:
                    continue
                day_str = tds[0]
                if "egp" in day_str.lower():
                    continue
                lowest_price = parse_float(tds[1])
                hist_store = tds[2] if len(tds) >= 3 else ""
                avg_price = parse_float(tds[3]) if len(tds) >= 4 else None
                if lowest_price is not None:
                    hist.append({
                        "source_name": SOURCE_NAME,
                        "source_product_id": meta["source_product_id"],
                        "source_barcode": barcode,
                        "product_name": title,
                        "store": f"{hist_store} (History)" if hist_store else "History",
                        "price_egp": lowest_price,
                        "unit_price_egp_litre": avg_price,
                        "availability": "",
                        "last_updated_raw": day_str,
                        "collected_at": collected_date,
                        "category_page": meta["category_page"],
                        "product_url": meta["product_url"],
                        "collection_method": f"{COLLECTION_METHOD}_history",
                        "source_category_listing_lowest_price": meta["source_category_listing_lowest_price"],
                        "source_category_listing_unit_price": meta["source_category_listing_unit_price"],
                        "source_category_listing_lowest_store": meta["source_category_listing_lowest_store"],
                    })
    return hist


def fetch_product_obs(session: requests.Session, meta: dict, collected_date: str) -> list[dict]:
    resp = session.get(meta["product_url"], headers=HEADERS, timeout=20)
    if "/check" in resp.url or resp.status_code == 403:
        raise RuntimeError(f"Blocked (/check or {resp.status_code})")
    resp.raise_for_status()

    soup = bs4.BeautifulSoup(resp.text, "html.parser")
    lines = [line.strip() for line in soup.get_text("\n").splitlines() if line.strip()]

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
            if ":" in line and line.split(":", 1)[1].strip():
                barcode = line.split(":", 1)[1].strip()
            elif idx + 1 < len(lines):
                barcode = lines[idx + 1]
            break

    obs = []
    price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)\s*·?$")

    for idx, line in enumerate(lines):
        m = price_pattern.match(line)
        if not m:
            continue

        store = m.group(1).strip()
        price_egp = float(m.group(2).replace(",", ""))
        next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
        next_2 = lines[idx + 2] if idx + 2 < len(lines) else ""

        unit_price = None
        if any(k in next_line.lower() for k in ("litre", "liter", "kg", "g ", "unit")):
            unit_price = parse_float(next_line)
            last_updated_raw = next_2
        else:
            last_updated_raw = next_line

        if "egp" in last_updated_raw.lower():
            continue

        window_text = " ".join(lines[max(0, idx - 2) : min(len(lines), idx + 5)]).lower()
        availability = ""
        if "out of stock" in window_text:
            availability = "Out of stock"
        elif "in stock" in window_text:
            availability = "In stock"

        obs.append({
            "source_name": SOURCE_NAME,
            "source_product_id": meta["source_product_id"],
            "source_barcode": barcode,
            "product_name": title,
            "store": store,
            "price_egp": price_egp,
            "unit_price_egp_litre": unit_price,
            "availability": availability,
            "last_updated_raw": last_updated_raw,
            "collected_at": collected_date,
            "category_page": meta["category_page"],
            "product_url": meta["product_url"],
            "collection_method": COLLECTION_METHOD,
            "source_category_listing_lowest_price": meta["source_category_listing_lowest_price"],
            "source_category_listing_unit_price": meta["source_category_listing_unit_price"],
            "source_category_listing_lowest_store": meta["source_category_listing_lowest_store"],
        })

    obs.extend(extract_history_rows(soup, meta, title, barcode, collected_date))
    return obs


def run_resume_requests():
    collected_date = datetime.now().strftime("%d/%m/%Y")
    all_obs, done_pids, done_urls = load_existing_d2()
    remaining = load_remaining_from_d1(done_pids, done_urls)
    obs_counter = len(all_obs) + 1

    print(f"Remaining products to fetch from D1: {len(remaining)}")
    if not remaining:
        print("مفيش منتجات متبقية.")
        return

    blocked_streak = 0
    try:
        with requests.Session() as session:
            total = len(remaining)
            for i, meta in enumerate(remaining, start=1):
                try:
                    obs_list = fetch_product_obs(session, meta, collected_date)
                    blocked_streak = 0
                    for item in obs_list:
                        item["observation_id"] = f"OBS{obs_counter:06d}"
                        all_obs.append(item)
                        obs_counter += 1
                    print(f"[{i}/{total}] OK ({meta['source_product_id']}) - {len(obs_list)} rows | total={len(all_obs)}")
                except Exception as e:
                    msg = str(e)
                    if "Blocked" in msg:
                        blocked_streak += 1
                        print(f"[{i}/{total}] BLOCKED #{blocked_streak} ({meta['source_product_id']})")
                        if blocked_streak >= 8:
                            print("STOP")
                            break
                        time.sleep(5.0)
                    else:
                        print(f"[{i}/{total}] ERR ({meta['source_product_id']}): {e}")

                if i % SAVE_EVERY_N == 0 and all_obs:
                    df_save = pd.DataFrame(all_obs, columns=D2_COLUMNS)
                    save_excel_safely(df_save, D2_CHECKPOINT_FILE)
                    save_excel_safely(df_save, D2_OUTPUT_FILE)
                    print(f"--- Saved progress: {len(all_obs)} rows ---")

                time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

    except KeyboardInterrupt:
        print("\n[STOPPED] جاري حفظ البيانات...")

    df_final = pd.DataFrame(all_obs, columns=D2_COLUMNS)
    saved_path = save_excel_safely(df_final, D2_OUTPUT_FILE)
    print(f"Done! Total rows: {len(df_final)} -> {saved_path}")


if __name__ == "__main__":
    run_resume_requests()



#=================================================
#=================================================
#=================================================
#=================================================
#D2



D1_MASTER_FILE = "FOOD_MEATD1.xlsx"
D2_OUTPUT_FILE = "FOOD_MEATD2.xlsx"
D2_CHECKPOINT_FILE = "FOOD_MEATD2_checkpoint.xlsx"
D2_BACKUP_FILE = "FOOD_MEATD2_bak.xlsx"

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page_and_history"

MIN_DELAY = 2.5
MAX_DELAY = 4.5
SAVE_EVERY_N = 15
MAX_CONSECUTIVE_BLOCKS = 6

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
    "Referer": "https://fattuta.com/eg/en/categories/meat-poultry-fish",
    "Connection": "keep-alive",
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
  m = re.search(r"([\d,.]+)", str(text or ""))
  if not m:
    return None
  try:
    return float(m.group(1).replace(",", ""))
  except ValueError:
    return None


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
  if os.path.exists(target_path):
    try:
      shutil.copy2(target_path, D2_BACKUP_FILE)
    except Exception:
      pass
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(target_path)
    fallback = f"{base}_unlocked_{ts}{ext or '.xlsx'}"
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path}' مفتوح. تم الحفظ في '{fallback}'.")
    return fallback


def load_existing_d2() -> tuple[list[dict], set[str], set[str]]:
  source_path = None
  if os.path.exists(D2_OUTPUT_FILE):
    source_path = D2_OUTPUT_FILE
  elif os.path.exists(D2_CHECKPOINT_FILE):
    source_path = D2_CHECKPOINT_FILE

  if not source_path:
    return [], set(), set()

  df = pd.read_excel(source_path)
  if df.empty:
    return [], set(), set()

  rows = []
  done_pids = set()
  done_urls = set()

  for _, r in df.iterrows():
    rec = {
        col: ("" if pd.isna(r.get(col)) else r.get(col)) for col in D2_COLUMNS
    }
    if "egp" in str(rec.get("last_updated_raw", "")).lower():
      continue
    rows.append(rec)

    pid = str(rec.get("source_product_id") or "").strip().lower()
    u = str(rec.get("product_url") or "").strip()
    if pid and pid != "nan":
      done_pids.add(pid)
    if u and u != "nan":
      done_urls.add(u)

  for idx, rec in enumerate(rows, start=1):
    rec["observation_id"] = f"OBS{idx:06d}"

  print(
      f"Loaded {len(rows)} clean rows from '{source_path}' ({len(done_pids)}"
      " products done)."
  )
  return rows, done_pids, done_urls


def load_remaining_from_d1(
    done_pids: set[str], done_urls: set[str]
) -> list[dict]:
  if not os.path.exists(D1_MASTER_FILE):
    raise FileNotFoundError(f"ملف '{D1_MASTER_FILE}' غير موجود.")

  df_d1 = pd.read_excel(D1_MASTER_FILE)
  remaining = []
  seen = set()

  for _, r in df_d1.iterrows():
    pid = str(r.get("source_product_id") or "").strip()
    pname = str(r.get("source_product_name") or "").strip()
    p_url = str(r.get("product_url") or "").strip()

    if (not pid or pid.lower() == "nan") and (
        not p_url or p_url.lower() == "nan"
    ):
      continue

    if not p_url or p_url.lower() == "nan":
      slug = re.sub(r"[^a-z0-9]+", "-", pname.lower()).strip("-")
      p_url = (
          f"https://fattuta.com/eg/en/product/{slug}-{pid.lower()}"
          if slug and slug != "nan"
          else f"https://fattuta.com/eg/en/product/{pid.lower()}"
      )

    pid_low = pid.lower()
    if pid_low in done_pids or p_url in done_urls:
      continue

    key = pid_low if pid_low and pid_low != "nan" else p_url
    if key in seen:
      continue
    seen.add(key)

    cat_page = r.get("category_page")
    try:
      cat_page = int(cat_page) if pd.notna(cat_page) else 14
    except Exception:
      cat_page = 14

    remaining.append({
        "category_page": cat_page,
        "product_url": p_url,
        "source_product_id": pid,
        "source_category_listing_lowest_price": None,
        "source_category_listing_unit_price": None,
        "source_category_listing_lowest_store": "",
    })

  return remaining


def extract_history_rows(
    soup: bs4.BeautifulSoup,
    meta: dict,
    title: str,
    barcode: str,
    collected_date: str,
) -> list[dict]:
  hist = []
  for tbl in soup.select("table"):
    headers = [
        re.sub(r"\s+", " ", th.get_text(" ", strip=True).lower())
        for th in tbl.find_all("th")
    ]
    if any("day" in h or "date" in h for h in headers) and any(
        "price" in h for h in headers
    ):
      for tr in tbl.select("tbody tr") or tbl.select("tr")[1:]:
        tds = [
            re.sub(r"\s+", " ", td.get_text(" ", strip=True))
            for td in tr.find_all("td")
        ]
        if len(tds) < 2:
          continue
        day_str = tds[0]
        if "egp" in day_str.lower():
          continue
        lowest_price = parse_float(tds[1])
        hist_store = tds[2] if len(tds) >= 3 else ""
        avg_price = parse_float(tds[3]) if len(tds) >= 4 else None
        if lowest_price is not None:
          hist.append({
              "source_name": SOURCE_NAME,
              "source_product_id": meta["source_product_id"],
              "source_barcode": barcode,
              "product_name": title,
              "store": f"{hist_store} (History)" if hist_store else "History",
              "price_egp": lowest_price,
              "unit_price_egp_litre": avg_price,
              "availability": "",
              "last_updated_raw": day_str,
              "collected_at": collected_date,
              "category_page": meta["category_page"],
              "product_url": meta["product_url"],
              "collection_method": f"{COLLECTION_METHOD}_history",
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
  return hist


def fetch_product_obs(
    session: requests.Session, meta: dict, collected_date: str
) -> list[dict]:
  resp = session.get(
      meta["product_url"], headers=HEADERS, timeout=20, allow_redirects=True
  )
  body_low = (resp.text or "").lower()
  if (
      "/check" in (resp.url or "").lower()
      or resp.status_code in (403, 429, 503)
      or "verifying you are human" in body_low
      or "just a moment" in body_low
  ):
    raise RuntimeError(f"Blocked (/check or {resp.status_code})")

  resp.raise_for_status()
  soup = bs4.BeautifulSoup(resp.text, "html.parser")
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
      if ":" in line and line.split(":", 1)[1].strip():
        barcode = line.split(":", 1)[1].strip()
      elif idx + 1 < len(lines):
        barcode = lines[idx + 1]
      break

  obs = []
  price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)\s*·?$")

  for idx, line in enumerate(lines):
    m = price_pattern.match(line)
    if not m:
      continue

    store = m.group(1).strip()
    price_egp = float(m.group(2).replace(",", ""))
    next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
    next_2 = lines[idx + 2] if idx + 2 < len(lines) else ""

    unit_price = None
    if any(k in next_line.lower() for k in ("litre", "liter", "kg", "g ", "unit")):
      unit_price = parse_float(next_line)
      last_updated_raw = next_2
    else:
      last_updated_raw = next_line

    if "egp" in last_updated_raw.lower():
      continue

    window_text = " ".join(
        lines[max(0, idx - 2) : min(len(lines), idx + 5)]
    ).lower()
    availability = ""
    if "out of stock" in window_text:
      availability = "Out of stock"
    elif "in stock" in window_text:
      availability = "In stock"

    obs.append({
        "source_name": SOURCE_NAME,
        "source_product_id": meta["source_product_id"],
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_price,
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

  obs.extend(extract_history_rows(soup, meta, title, barcode, collected_date))
  return obs


def run_safe_resume():
  collected_date = datetime.now().strftime("%d/%m/%Y")
  all_obs, done_pids, done_urls = load_existing_d2()
  remaining = load_remaining_from_d1(done_pids, done_urls)
  obs_counter = len(all_obs) + 1

  print(f"Remaining products to fetch from D1: {len(remaining)}")
  if not remaining:
    df_final = pd.DataFrame(all_obs, columns=D2_COLUMNS)
    saved_path = save_excel_safely(df_final, D2_OUTPUT_FILE)
    print(f"Nothing remaining! Total rows: {len(df_final)} -> {saved_path}")
    return

  blocked_streak = 0
  try:
    with requests.Session() as session:
      total = len(remaining)
      for i, meta in enumerate(remaining, start=1):
        try:
          obs_list = fetch_product_obs(session, meta, collected_date)
          blocked_streak = 0
          for item in obs_list:
            item["observation_id"] = f"OBS{obs_counter:06d}"
            all_obs.append(item)
            obs_counter += 1
          print(
              f"[{i}/{total}] OK ({meta['source_product_id']}) - {len(obs_list)}"
              f" rows | total={len(all_obs)}"
          )
        except Exception as e:
          msg = str(e)
          if "Blocked" in msg:
            blocked_streak += 1
            print(
                f"[{i}/{total}] BLOCKED #{blocked_streak}"
                f" ({meta['source_product_id']})"
            )
            if blocked_streak >= MAX_CONSECUTIVE_BLOCKS:
              print(
                  "[STOP] check — تم الحفظ بأمان؛ جربي"
              
              )
              break
            time.sleep(4.0)
          else:
            print(f"[{i}/{total}] ERR ({meta['source_product_id']}): {e}")

        if i % SAVE_EVERY_N == 0 and all_obs:
          df_save = pd.DataFrame(all_obs, columns=D2_COLUMNS)
          save_excel_safely(df_save, D2_CHECKPOINT_FILE)
          save_excel_safely(df_save, D2_OUTPUT_FILE)
          print(f"--- Saved progress: {len(all_obs)} rows ---")

        time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

  except KeyboardInterrupt:
    print("\n[STOPPED] جاري حفظ البيانات...")

  df_final = pd.DataFrame(all_obs, columns=D2_COLUMNS)
  saved_path = save_excel_safely(df_final, D2_OUTPUT_FILE)
  print(f"Done! Total rows: {len(df_final)} -> {saved_path}")


if __name__ == "__main__":
  run_safe_resume()



#===============================================
#===============================================
#===============================================
#===============================================

#D3


# اربطه بملفات D2 و D1 الخاصة بـ Meat, Poultry & Fish
D2_FILES = ["FOOD_MEATD2.xlsx", "FOOD_MEATD2_checkpoint.xlsx"]
D1_FILE = "FOOD_MEATD1.xlsx"
D03_OUTPUT_FILE = "FOOD_MEATD3_Retailer_Master.xlsx"

BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/meat-poultry-fish"
START_PAGE = 1
END_PAGE = 26

FETCH_FROM_WEB_IF_EMPTY = False
INCLUDE_D1_LISTING_STORES = True

DEFAULT_COUNTRY = "Egypt"

D03_COLUMNS = [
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

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
}


def normalize_retailer_name(raw_name: str) -> str:
  cleaned = re.sub(r"\s+", " ", str(raw_name or "")).strip()
  if not cleaned or cleaned.lower() in {"nan", "none", "history"}:
    return ""

  cleaned = cleaned.split("·")[0].strip()
  cleaned = re.sub(r"\s*\(history\)\s*$", "", cleaned, flags=re.IGNORECASE).strip()

  cleaned_no_suffix = re.sub(
      r"\b(Cheapest|Lowest price|Price being updated|In stock|Out of stock)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  ).strip(" -·|")

  key = re.sub(r"[^a-z0-9\s]", " ", cleaned_no_suffix.lower())
  key = re.sub(r"\s+", " ", key).strip()

  if not key:
    return ""

  if key in CHAIN_CANONICAL_MAP:
    return CHAIN_CANONICAL_MAP[key]

  for k, canonical in CHAIN_CANONICAL_MAP.items():
    if re.search(r"\b" + re.escape(k) + r"\b", key):
      return canonical

  return cleaned_no_suffix


def extract_stores_from_d2(paths: list[str]) -> list[str]:
  stores = []
  for path in paths:
    if not os.path.exists(path):
      continue
    df = pd.read_excel(path)
    if df.empty:
      continue
    if "store" in df.columns:
      stores.extend(df["store"].dropna().astype(str).tolist())
    if "source_category_listing_lowest_store" in df.columns:
      stores.extend(
          df["source_category_listing_lowest_store"].dropna().astype(str).tolist()
      )
    if stores:
      print(f"Loaded store candidates from '{path}'")
      break
  return stores


def extract_stores_from_d1(path: str) -> list[str]:
  if not INCLUDE_D1_LISTING_STORES or not os.path.exists(path):
    return []
  df = pd.read_excel(path)
  if df.empty:
    return []
  out = []
  for col in ("source_category_listing_lowest_store", "store"):
    if col in df.columns:
      out.extend(df[col].dropna().astype(str).tolist())
  return out


def build_page_url(base_url: str, page_num: int) -> str:
  if page_num == 1:
    return base_url
  sep = "&" if "?" in base_url else "?"
  return f"{base_url}{sep}page={page_num}"


def extract_stores_from_fattuta(
    base_url: str, start_page: int, end_page: int
) -> list[str]:
  raw_stores = []
  price_pattern = re.compile(r"^(.+?)\s*·\s*EGP\s*[\d,.]+")

  with requests.Session() as session:
    for page_num in range(start_page, end_page + 1):
      page_url = build_page_url(base_url, page_num)
      try:
        resp = session.get(page_url, headers=HEADERS, timeout=20)
        if "/check" in (resp.url or "").lower():
          print(f"[Page {page_num}/{end_page}] BLOCKED (/check)")
          continue
        resp.raise_for_status()
        soup = bs4.BeautifulSoup(resp.text, "html.parser")

        for tr in soup.select("table tbody tr") or soup.select("table tr")[1:]:
          for td in tr.find_all("td"):
            c = td.get_text(" ", strip=True)
            if "·" in c and "egp" not in c.lower():
              raw_stores.append(c.split("·")[0].strip())

        seen_prod = set()
        for a in soup.select('a[href*="/product/"]'):
          p_url = urljoin(page_url, a["href"])
          if p_url in seen_prod:
            continue
          seen_prod.add(p_url)
          try:
            p_resp = session.get(p_url, headers=HEADERS, timeout=20)
            if "/check" in (p_resp.url or "").lower():
              continue
            p_resp.raise_for_status()
            p_soup = bs4.BeautifulSoup(p_resp.text, "html.parser")
            for line in p_soup.get_text("\n").splitlines():
              m = price_pattern.match(line.strip())
              if m:
                raw_stores.append(m.group(1).strip())
            time.sleep(0.8)
          except Exception:
            continue

        print(f"[Page {page_num}/{end_page}] Collected store candidates")
      except Exception as e:
        print(f"[Page {page_num}/{end_page}] ERR: {e}")

      time.sleep(1.5)

  return raw_stores


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(target_path)
    fallback = f"{base}_unlocked_{ts}{ext or '.xlsx'}"
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path}' مفتوح. تم الحفظ في '{fallback}'.")
    return fallback


def build_d03_retailer_master() -> pd.DataFrame:
  existing_df = pd.DataFrame(columns=D03_COLUMNS)
  if os.path.exists(D03_OUTPUT_FILE):
    existing_df = pd.read_excel(D03_OUTPUT_FILE)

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

  if not raw_candidates and FETCH_FROM_WEB_IF_EMPTY:
    raw_candidates = extract_stores_from_fattuta(
        BASE_CATEGORY_URL, START_PAGE, END_PAGE
    )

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

  for chain in unique_chains:
    key = chain.lower()
    prev = existing_by_name.get(key, {})
    verified = VERIFIED_RETAILER_META.get(chain, {})

    retailer_id = str(prev.get("retailer_id") or "").strip()
    if not retailer_id or retailer_id.lower() == "nan":
      retailer_id = f"R{next_num:04d}"
      next_num += 1

    def clean_field(val, fallback=""):
      s = str(val or "").strip()
      return "" if s.lower() == "nan" else (s or fallback)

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

  df_d03 = pd.DataFrame(final_rows, columns=D03_COLUMNS)
  saved_path = save_excel_safely(df_d03, D03_OUTPUT_FILE)
  print(f"Saved {len(df_d03)} unique retailers -> {saved_path}")
  return df_d03


if __name__ == "__main__":
  build_d03_retailer_master()



#=========================================
#=========================================
#=========================================
#=========================================

#D4


D03_FILE = "FOOD_MEATD3_Retailer_Master.xlsx"
D02_FILES = [
    "FOOD_MEATD2.xlsx",
    "FOOD_MEATD2_checkpoint.xlsx",
]
D02B_FILES = []  

D04_OUTPUT_FILE = "FOOD_MEATD4_Digital_Retailer_Frame.xlsx"
CATEGORY_NAME = "Meat, Poultry & Fish"
SALES_CHANNEL = "Online"
SELECTION_METHOD = "Source-based / Non-probability"
REFERENCE_DATE = datetime.now().strftime("%d/%m/%Y")

SCAN_WEB_IF_NO_OBS = False

SOURCES = {
    "Fattuta": {
        "url": "https://fattuta.com/eg/en/categories/meat-poultry-fish",
        "max_pages": 26,
        "default_geo": "Egypt (Online price comparison)",
        "default_evidence": "Fattuta Egypt Meat, Poultry & Fish category & product store tables",
    },
}

D04_COLUMNS = [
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

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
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


def load_d03_lookup(d03_path: str) -> dict[str, dict]:
  if not os.path.exists(d03_path):
    return {}
  df_d03 = pd.read_excel(d03_path)
  lookup = {}
  for _, row in df_d03.iterrows():
    r_name = normalize_retailer_name(row.get("retailer_name", ""))
    if r_name:
      lookup[r_name.lower()] = {
          "retailer_id": str(row.get("retailer_id") or "").strip(),
          "retailer_name": r_name,
          "retailer_type": (
              ""
              if str(row.get("retailer_type") or "").strip().lower() == "nan"
              else str(row.get("retailer_type") or "").strip()
          ),
      }
  return lookup


def load_observations_from_files(
    file_list: list[str], default_source: str
) -> tuple[list[tuple[str, str]], dict[str, dict[str, set[str]]]]:
  pairs = []
  counts_sets: dict[str, dict[str, set[str]]] = {}

  for path in file_list:
    if not os.path.exists(path):
      continue
    df = pd.read_excel(path)
    if df.empty or "store" not in df.columns:
      continue

    for _, row in df.iterrows():
      src = (
          str(row.get("source_name") or "").strip()
          if "source_name" in df.columns
          else ""
      )
      if not src or src.lower() == "nan":
        src = default_source
      st = normalize_retailer_name(row.get("store", ""))
      if not st:
        continue

      pairs.append((src, st))
      prod_key = str(
          row.get("source_product_id") or row.get("product_url") or ""
      ).strip()
      if prod_key and prod_key.lower() != "nan":
        counts_sets.setdefault(src, {}).setdefault(st, set()).add(prod_key)

    print(f"Loaded observations from '{path}' ({len(df)} rows)")
    break  

  return pairs, counts_sets


def build_page_url(base_url: str, page_num: int) -> str:
  if page_num == 1:
    return base_url
  sep = "&" if "?" in base_url else "?"
  return f"{base_url}{sep}page={page_num}"


def scan_category_source_stores(
    source_name: str, cfg: dict
) -> tuple[dict[str, int], str]:
  store_product_counts: dict[str, set[str]] = {}
  evidence_notes = [cfg["default_evidence"]]
  base_url = cfg["url"]
  max_pages = cfg["max_pages"]

  with requests.Session() as session:
    for page_num in range(1, max_pages + 1):
      page_url = build_page_url(base_url, page_num)
      try:
        resp = session.get(page_url, headers=HEADERS, timeout=20)
        if "/check" in (resp.url or "").lower():
          print(f"[{source_name} p.{page_num}] BLOCKED (/check)")
          break
        resp.raise_for_status()
        soup = bs4.BeautifulSoup(resp.text, "html.parser")

        rows = soup.select("table tbody tr")
        if not rows and page_num > 1:
          break

        for tr in rows:
          link = tr.select_one(
              'a[href*="/product/"], a[href*="/p/"], a[href]'
          )
          prod_key = (
              link["href"].strip()
              if link and link.has_attr("href")
              else tr.get_text(" ", strip=True)[:60]
          )
          for td in tr.find_all("td"):
            cell = td.get_text(" ", strip=True)
            if "·" in cell and "egp" not in cell.lower():
              st = normalize_retailer_name(cell.split("·")[0])
              if st:
                store_product_counts.setdefault(st, set()).add(prod_key)
      except Exception as e:
        print(f"[{source_name} p.{page_num}] Note: {e}")
        if page_num > 1:
          break
      time.sleep(1.2)

  counts_out = {st: len(prods) for st, prods in store_product_counts.items()}
  return counts_out, " | ".join(dict.fromkeys(evidence_notes))


def save_excel_safely(df: pd.DataFrame, target_path: str) -> str:
  try:
    df.to_excel(target_path, index=False)
    return target_path
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(target_path)
    fallback = f"{base}_unlocked_{ts}{ext or '.xlsx'}"
    df.to_excel(fallback, index=False)
    print(f"[WARN] '{target_path}' مفتوح. تم الحفظ في '{fallback}'.")
    return fallback


def build_d04_frame() -> pd.DataFrame:
  d03_lookup = load_d03_lookup(D03_FILE)

  existing_df = pd.DataFrame(columns=D04_COLUMNS)
  if os.path.exists(D04_OUTPUT_FILE):
    existing_df = pd.read_excel(D04_OUTPUT_FILE)

  existing_by_key = {}
  max_frame_num = 0
  for _, row in existing_df.iterrows():
    src = str(row.get("source_name") or "").strip()
    r_name = normalize_retailer_name(row.get("retailer_name", ""))
    if src and r_name:
      existing_by_key[(src.lower(), r_name.lower())] = row.to_dict()
    m_id = re.search(r"(\d+)$", str(row.get("frame_id") or ""))
    if m_id:
      max_frame_num = max(max_frame_num, int(m_id.group(1)))

  observed_pairs = []
  source_counts_map: dict[str, dict[str, int]] = {}
  source_evidence_map: dict[str, str] = {}

  pairs_d2, counts_d2 = load_observations_from_files(D02_FILES, "Fattuta")
  observed_pairs.extend(pairs_d2)
  for src, st_map in counts_d2.items():
    source_counts_map.setdefault(src, {}).update(
        {st: len(prods) for st, prods in st_map.items()}
    )

  if D02B_FILES:
    pairs_d2b, counts_d2b = load_observations_from_files(
        D02B_FILES, "Secondary Source"
    )
    observed_pairs.extend(pairs_d2b)
    for src, st_map in counts_d2b.items():
      source_counts_map.setdefault(src, {}).update(
          {st: len(prods) for st, prods in st_map.items()}
      )

  if not observed_pairs and SCAN_WEB_IF_NO_OBS:
    for src_name, cfg in SOURCES.items():
      counts, ev = scan_category_source_stores(src_name, cfg)
      source_counts_map[src_name] = counts
      source_evidence_map[src_name] = ev
      for st_name in counts:
        observed_pairs.append((src_name, st_name))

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
    d03_info = d03_lookup.get(st_name.lower(), {})
    src_cfg = SOURCES.get(src_name, {})

    def clean_field(val, fallback=""):
      s = str(val or "").strip()
      return "" if s.lower() == "nan" else (s or fallback)

    frame_id = clean_field(prev.get("frame_id"))
    if not frame_id:
      frame_id = f"F{next_frame_num:04d}"
      next_frame_num += 1

    retailer_id = clean_field(prev.get("retailer_id"), d03_info.get("retailer_id", ""))
    retailer_type = clean_field(
        prev.get("retailer_type"), d03_info.get("retailer_type", "")
    )

    prod_count = source_counts_map.get(src_name, {}).get(st_name)
    base_evidence = source_evidence_map.get(
        src_name, src_cfg.get("default_evidence", f"{src_name} observations")
    )
    if prod_count is not None:
      coverage_evidence = (
          f"{base_evidence}; listed products in {CATEGORY_NAME}: {prod_count}"
      )
    else:
      coverage_evidence = f"{base_evidence}; observed in D02"

    geographic_coverage = clean_field(
        prev.get("geographic_coverage"), src_cfg.get("default_geo", "")
    )

    rule = ELIGIBILITY_RULES.get(st_name.lower(), {})
    frame_status = clean_field(prev.get("frame_status"), rule.get("frame_status", "Pending"))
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

  df_d04 = pd.DataFrame(rows_out, columns=D04_COLUMNS)
  saved_path = save_excel_safely(df_d04, D04_OUTPUT_FILE)
  print(f"Saved {len(df_d04)} frame records -> {saved_path}")
  return df_d04


if __name__ == "__main__":
  build_d04_frame()
