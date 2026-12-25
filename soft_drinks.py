
#---------------------------------SOFT DRINKS---------------------------------
#-----------------------------------------------------------------------------
#D1 MASTER PRODUCTS

from datetime import datetime
import os
import re
import time
from urllib.parse import urljoin
import bs4
import pandas as pd
import requests

BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/beverages/soft-drinks"
START_PAGE = 1
END_PAGE = 26

SOURCE_NAME = "Fattuta"
CATEGORY_NAME = "Soft Drinks"
D1_OUTPUT_FILE = "fattuta_d1_master_p1_p26.xlsx"
D1_CHECKPOINT_FILE = "fattuta_d1_checkpoint.xlsx"

FETCH_PRODUCT_PAGE_FOR_BARCODE = True

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
}

BRANDS = [
    "Coca-Cola",
    "Coca Cola",
    "Pepsi",
    "7 Up",
    "7up",
    "Sprite",
    "Fanta",
    "Mirinda",
    "Mountain Dew",
    "Schweppes",
    "V7",
    "Green Cola",
    "Green",
    "Big",
    "Spiro Spathis",
    "SoPlus",
    "So Plus",
    "Zee",
    "Double Dare",
    "Maxi",
    "Ten",
    "Willy’s",
    "Pop",
    "Chupa Chups",
    "Vanilla Cream",
    "Orange and Cream",
    "Freez",
    "Barbican",
    "Monster",
    "Red Bull",
    "Sting",
    "Powerade",
    "Fury",
    "Power Horse",
    "Moussy",
    "Shnider",
    "Volt",
    "Jago",
]

MANUFACTURERS = {
    "Coca-Cola": "The Coca-Cola Company",
    "Coca Cola": "The Coca-Cola Company",
    "Sprite": "The Coca-Cola Company",
    "Fanta": "The Coca-Cola Company",
    "Schweppes": "The Coca-Cola Company",
    "Pepsi": "PepsiCo",
    "7 Up": "PepsiCo",
    "7up": "PepsiCo",
    "Mirinda": "PepsiCo",
    "Mountain Dew": "PepsiCo",
    "Sting": "PepsiCo (Sting)",
    "Powerade": "The Coca-Cola Company (Powerade)",
    "V7": "V7 (Egyptian Beverage Co.)",
    "Green Cola": "Green Cola Hellas",
    "Green": "Green Cola Hellas",
    "Big": "Big Cola (AJE Group / Egyptian Co.)",
    "Volt": "Volt Energy (AJE Group)",
    "Spiro Spathis": "MIMV (Spiro Spathis)",
    "Barbican": "Aujan Coca-Cola Beverages Company (ACCBC)",
    "Monster": "Monster Beverage Corporation",
    "Red Bull": "Red Bull GmbH",
    "Power Horse": "Power Horse Energy Drinks GmbH",
    "Moussy": "Carlsberg Group (Moussy)",
    "Shnider": "Shnider Beverage",
    "Freez": "Kassatly Chtaura (Freez)",
    "Chupa Chups": "Perfetti Van Melle (Chupa Chups)",
    "Maxi": "Maxi Beverage",
    "Ten": "Ten Beverage",
    "Zee": "Zee Beverage",
    "Double Dare": "Double Dare Beverage",
    "Willy’s": "Willy’s Beverage",
    "Pop": "Pop Beverage",
    "Fury": "Fury (Egyptian Co.)",
    "Jago": "Jago Energy",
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
      r"(\d+(?:\.\d+)?\s*(?:L|Liter|Litres|ml|Ml|m))\b", name, re.IGNORECASE
  )
  if not m:
    return "-"
  val = m.group(1).strip()
  val = re.sub(r"\b(Liter|Litres)\b", "L", val, flags=re.IGNORECASE)
  val = re.sub(r"\bMl\b", "ml", val)
  return "330 ml" if val.lower() == "330 m" else val


def extract_brand(name: str) -> str:
  lower_name = name.lower()
  for b in sorted(BRANDS, key=len, reverse=True):
    if re.search(r"\b" + re.escape(b.lower()) + r"\b", lower_name):
      if b.lower() in ("7up", "7 up"):
        return "7 Up"
      if b.lower() in ("coca cola", "coca-cola"):
        return "Coca-Cola"
      if b.lower() in ("soplus", "so plus"):
        return "SoPlus"
      return b
  first_word = name.split()[0] if name.split() else ""
  return "" if re.fullmatch(r"[\d.,]+", first_word) else first_word


def extract_package(name: str, size: str) -> str:
  n = name.lower()
  if "water enhancer" in n or "48 ml" in size.lower():
    return "Dropper Bottle (48 ml)"
  if "glass" in n:
    return "Glass Bottle"
  if "can" in n:
    return "Can"
  if size in ("300 ml", "330 ml", "250 ml", "240 ml", "320 ml", "355 ml"):
    return "Can / Glass Bottle"
  if size != "-":
    return "Plastic Bottle"
  return "-"


def extract_variant(name: str, brand: str) -> str:
  cleaned = name
  if brand:
    cleaned = re.sub(
        r"\b" + re.escape(brand) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  for word in [
      "Carbonated Water",
      "Carbonated Drink",
      "Carbonated Soft Drink",
      "Sparkling Water",
      "Sparkling Beverage",
      "Sparkling Drink",
      "Soft Drink",
      "Soda Drink",
      "Food Product",
      "Water Enhancer",
      "Can",
      "Bottle",
      "Glass",
      "Liter",
      "Litres",
      "ml",
      "Ml",
      "-",
  ]:
    cleaned = re.sub(
        r"\b" + re.escape(word) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  cleaned = re.sub(r"\d+(?:\.\d+)?\s*(?:L|ml|m)\b", "", cleaned, flags=re.IGNORECASE)
  cleaned = re.sub(r"\s+", " ", cleaned).strip(" -·/")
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
  records = []
  seen_ids = set()
  counter = 1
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

  if os.path.exists(D1_CHECKPOINT_FILE):
    os.remove(D1_CHECKPOINT_FILE)

  print(f"D1 Done! Total rows: {len(df_d1)} -> {D1_OUTPUT_FILE}")
  return df_d1


if __name__ == "__main__":
  run_d1()

#==============================================
#==============================================
#==============================================
#==============================================

#D2


BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/beverages/soft-drinks"
START_PAGE = 1
END_PAGE = 26

SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page"
D2_OUTPUT_FILE = "fattuta_d2_stores_p1_p26.xlsx"
D2_CHECKPOINT_FILE = "fattuta_d2_checkpoint.xlsx"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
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
    if "/ lit" in low or "per lit" in low:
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
    base_url: str, start_page: int, end_page: int
) -> list[dict]:
  seen_urls = set()
  items = []

  for page_num in range(start_page, end_page + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      resp = requests.get(page_url, headers=HEADERS, timeout=20)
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

    time.sleep(1.5)

  return items


def parse_product_page_observations(
    meta: dict, obs_start_idx: int, collected_date: str
) -> list[dict]:
  resp = requests.get(meta["product_url"], headers=HEADERS, timeout=20)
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

    if "litre" in next_line.lower() or "liter" in next_line.lower():
      unit_price_litre = parse_float(next_line)
      last_updated_raw = next_2
    else:
      last_updated_raw = next_line

    window_text = " ".join(lines[max(0, idx - 2) : min(len(lines), idx + 5)]).lower()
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
  products = collect_category_products(BASE_CATEGORY_URL, START_PAGE, END_PAGE)
  print(f"Total unique products for D2: {len(products)}")

  all_obs = []
  obs_counter = 1
  collected_date = datetime.now().strftime("%d/%m/%Y")
  total = len(products)

  for i, meta in enumerate(products, start=1):
    try:
      obs_list = parse_product_page_observations(
          meta, obs_counter, collected_date
      )
      all_obs.extend(obs_list)
      obs_counter += len(obs_list)
      print(
          f"[{i}/{total}] (P{meta['category_page']}) OK - {len(obs_list)} stores"
      )
    except Exception as e:
      print(
          f"[{i}/{total}] (P{meta['category_page']}) ERR - {meta['product_url']}: {e}"
      )

    if i % 50 == 0 and all_obs:
      pd.DataFrame(all_obs, columns=D2_COLUMNS).to_excel(
          D2_CHECKPOINT_FILE, index=False
      )
      print(f"--- D2 Checkpoint saved ({len(all_obs)} rows) ---")

    time.sleep(1.5)

  df_d2 = pd.DataFrame(all_obs, columns=D2_COLUMNS)
  df_d2.to_excel(D2_OUTPUT_FILE, index=False)

  if os.path.exists(D2_CHECKPOINT_FILE):
    os.remove(D2_CHECKPOINT_FILE)

  print(f"D2 Done! Total rows: {len(df_d2)} -> {D2_OUTPUT_FILE}")
  return df_d2


if __name__ == "__main__":
  run_d2()


#============================================
#============================================
#============================================
#============================================

#D03  Retailer Master


D02_FILE = "fattuta_d2_stores_p1_p26.xlsx"
D03_OUTPUT_FILE = "D03_Retailer_Master.xlsx"

BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/beverages/soft-drinks"
START_PAGE = 1
END_PAGE = 26
FETCH_FROM_WEB_IF_NO_D02 = True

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
}

VERIFIED_RETAILER_META = {
    "Carrefour": {
        "retailer_type": "Hypermarket",
        "retailer_country": "Egypt",
        "retailer_website": "https://www.carrefouregypt.com",
    },
    "Breadfast": {
        "retailer_country": "Egypt",
        "retailer_website": "https://breadfast.com",
    },
    "Rabbit": {
        "retailer_country": "Egypt",
        "retailer_website": "https://rabbitmart.com",
    },
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
}


def normalize_retailer_name(raw_name: str) -> str:
  cleaned = re.sub(r"\s+", " ", str(raw_name or "")).strip()
  if not cleaned:
    return ""

  cleaned = cleaned.split("·")[0].strip()

  cleaned_no_suffix = re.sub(
      r"\b(Cheapest|Lowest price|Price being updated|In stock|Out of stock)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  ).strip(" -·|")

  key = re.sub(r"[^a-z0-9\s]", " ", cleaned_no_suffix.lower())
  key = re.sub(r"\s+", " ", key).strip()

  if key in CHAIN_CANONICAL_MAP:
    return CHAIN_CANONICAL_MAP[key]

  for k, canonical in CHAIN_CANONICAL_MAP.items():
    if re.search(r"\b" + re.escape(k) + r"\b", key):
      return canonical

  return cleaned_no_suffix


def extract_stores_from_d02(d02_path: str) -> list[str]:
  if not os.path.exists(d02_path):
    return []
  df_d02 = pd.read_excel(d02_path)
  if df_d02.empty or "store" not in df_d02.columns:
    return []
  return [str(x) for x in df_d02["store"].dropna().tolist()]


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

  for page_num in range(start_page, end_page + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      resp = requests.get(page_url, headers=HEADERS, timeout=20)
      resp.raise_for_status()
      soup = bs4.BeautifulSoup(resp.text, "html.parser")

      for tr in soup.select("table tbody tr") or soup.select("table tr")[1:]:
        tds = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
        for c in tds:
          if "·" in c and "egp" not in c.lower():
            raw_stores.append(c.split("·")[0].strip())

      seen_prod = set()
      for a in soup.select('a[href*="/product/"]'):
        p_url = urljoin(page_url, a["href"])
        if p_url in seen_prod:
          continue
        seen_prod.add(p_url)
        try:
          p_resp = requests.get(p_url, headers=HEADERS, timeout=20)
          p_resp.raise_for_status()
          p_soup = bs4.BeautifulSoup(p_resp.text, "html.parser")
          for line in p_soup.get_text("\n").splitlines():
            m = price_pattern.match(line.strip())
            if m:
              raw_stores.append(m.group(1).strip())
          time.sleep(0.5)
        except Exception:
          continue

      print(f"[Page {page_num}/{end_page}] Collected store candidates")
    except Exception as e:
      print(f"[Page {page_num}/{end_page}] ERR: {e}")

    time.sleep(1.0)

  return raw_stores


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

  raw_candidates = extract_stores_from_d02(D02_FILE)
  if not raw_candidates and FETCH_FROM_WEB_IF_NO_D02:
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
    if not retailer_id:
      retailer_id = f"R{next_num:04d}"
      next_num += 1

    retailer_group = str(prev.get("retailer_group") or "").strip()
    if retailer_group.lower() == "nan":
      retailer_group = ""

    retailer_type = str(
        prev.get("retailer_type") or verified.get("retailer_type") or ""
    ).strip()
    if retailer_type.lower() == "nan":
      retailer_type = ""

    retailer_country = str(
        prev.get("retailer_country")
        or verified.get("retailer_country")
        or DEFAULT_COUNTRY
    ).strip()

    retailer_website = str(
        prev.get("retailer_website") or verified.get("retailer_website") or ""
    ).strip()
    if retailer_website.lower() == "nan":
      retailer_website = ""

    final_rows.append({
        "retailer_id": retailer_id,
        "retailer_name": chain,
        "retailer_group": retailer_group,
        "retailer_type": retailer_type,
        "retailer_country": retailer_country,
        "retailer_website": retailer_website,
    })

  df_d03 = pd.DataFrame(final_rows, columns=D03_COLUMNS)
  df_d03.to_excel(D03_OUTPUT_FILE, index=False)
  print(f"Saved {len(df_d03)} unique retailers -> {D03_OUTPUT_FILE}")
  return df_d03


if __name__ == "__main__":
  build_d03_retailer_master()



#==========================================
#==========================================
#==========================================
#==========================================

#D04 


D03_FILE = "D03_Retailer_Master.xlsx"
D02_FILES = [
    "fattuta_d2_stores_p1_p26.xlsx",
    "D02_Store_Observations.xlsx",
]
D02B_FILES = [
    "D02B_Store_Observations.xlsx",
    "angry_shopper_d2b_stores.xlsx",
]

D04_OUTPUT_FILE = "D04_Digital_Retailer_Frame.xlsx"
CATEGORY_NAME = "Soft Drinks"
SALES_CHANNEL = "Online"
SELECTION_METHOD = "Source-based / Non-probability"
REFERENCE_DATE = datetime.now().strftime("%d/%m/%Y")

SOURCES = {
    "Fattuta": {
        "url": "https://fattuta.com/eg/en/categories/beverages/soft-drinks",
        "max_pages": 26,
        "default_geo": "Egypt (Online price comparison)",
        "default_evidence": "Fattuta Egypt Soft Drinks category & product store tables",
    },
    "The Angry Shopper": {
        "url": "https://theangryshopper.com/aisles/drinks/soft-drinks",
        "max_pages": 26,
        "default_geo": "Cairo / selected delivery zones (up to 9 tracked stores)",
        "default_evidence": "The Angry Shopper Soft Drinks aisle & store coverage disclosures",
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
}

ELIGIBILITY_RULES = {
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
}


def normalize_retailer_name(raw_name: str) -> str:
  cleaned = re.sub(r"\s+", " ", str(raw_name or "")).strip()
  if not cleaned or cleaned.lower() == "nan":
    return ""
  cleaned = cleaned.split("·")[0].strip()
  cleaned = re.sub(
      r"\b(Cheapest|Lowest price|Price being updated|In stock|Out of stock)\b",
      "",
      cleaned,
      flags=re.IGNORECASE,
  ).strip(" -·|")

  key = re.sub(r"[^a-z0-9\s]", " ", cleaned.lower())
  key = re.sub(r"\s+", " ", key).strip()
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
) -> list[tuple[str, str]]:
  pairs = []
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
      if st:
        pairs.append((src, st))
  return pairs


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

  for page_num in range(1, max_pages + 1):
    page_url = build_page_url(base_url, page_num)
    try:
      resp = requests.get(page_url, headers=HEADERS, timeout=20)
      resp.raise_for_status()
      soup = bs4.BeautifulSoup(resp.text, "html.parser")

      page_text = soup.get_text(" ", strip=True)
      m_stores = re.search(
          r"(\d+\s+stores|\b9\s+stores\b|cairo|delivery)",
          page_text,
          flags=re.IGNORECASE,
      )
      if m_stores and page_num == 1:
        evidence_notes.append(
            f"Category page p.1 mentions '{m_stores.group(0)}'"
        )

      rows = soup.select("table tbody tr")
      found_any = False

      for tr in rows:
        found_any = True
        link = tr.select_one('a[href*="/product/"], a[href*="/p/"], a[href]')
        prod_key = (
            link["href"].strip()
            if link and link.has_attr("href")
            else tr.get_text(" ", strip=True)[:60]
        )
        tds = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
        for cell in tds:
          if "·" in cell and "egp" not in cell.lower():
            st = normalize_retailer_name(cell.split("·")[0])
            if st:
              store_product_counts.setdefault(st, set()).add(prod_key)

      if not found_any and page_num > 1:
        break

    except Exception as e:
      print(f"[{source_name} p.{page_num}] Note: {e}")
      if page_num > 1:
        break

    time.sleep(1.0)

  counts_out = {st: len(prods) for st, prods in store_product_counts.items()}
  evidence_str = " | ".join(dict.fromkeys(evidence_notes))
  return counts_out, evidence_str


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

 #D02 و D02B
  observed_pairs = []
  observed_pairs.extend(load_observations_from_files(D02_FILES, "Fattuta"))
  observed_pairs.extend(
      load_observations_from_files(D02B_FILES, "The Angry Shopper")
  )

  source_counts_map = {}
  source_evidence_map = {}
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

    frame_id = str(prev.get("frame_id") or "").strip()
    if not frame_id or frame_id.lower() == "nan":
      frame_id = f"F{next_frame_num:04d}"
      next_frame_num += 1

    retailer_id = str(
        prev.get("retailer_id") or d03_info.get("retailer_id") or ""
    ).strip()
    if retailer_id.lower() == "nan":
      retailer_id = ""

    retailer_type = str(
        prev.get("retailer_type") or d03_info.get("retailer_type") or ""
    ).strip()
    if retailer_type.lower() == "nan":
      retailer_type = ""

    prod_count = source_counts_map.get(src_name, {}).get(st_name)
    base_evidence = source_evidence_map.get(
        src_name, src_cfg.get("default_evidence", "")
    )
    if prod_count is not None:
      coverage_evidence = (
          f"{base_evidence}; listed products in {CATEGORY_NAME}: {prod_count}"
      )
    else:
      coverage_evidence = f"{base_evidence}; observed in D02/D02B"

    geographic_coverage = str(prev.get("geographic_coverage") or "").strip()
    if not geographic_coverage or geographic_coverage.lower() == "nan":
      geographic_coverage = src_cfg.get("default_geo", "")

    rule = ELIGIBILITY_RULES.get(st_name.lower(), {})
    frame_status = str(prev.get("frame_status") or "").strip()
    if not frame_status or frame_status.lower() == "nan":
      frame_status = rule.get("frame_status", "Pending")

    exclusion_reason = str(prev.get("exclusion_reason") or "").strip()
    if exclusion_reason.lower() == "nan":
      exclusion_reason = ""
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
  df_d04.to_excel(D04_OUTPUT_FILE, index=False)
  print(f"Saved {len(df_d04)} frame records -> {D04_OUTPUT_FILE}")
  return df_d04


if __name__ == "__main__":
  build_d04_frame()


