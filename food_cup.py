


from datetime import datetime
import os
from pathlib import Path
import re
import time
from urllib.parse import urljoin
import bs4
import pandas as pd
import requests
import random
import shutil
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


# D1 MASTER PRODUCTS - FOOD CUPBOARD

BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/food-cupboard"
START_PAGE = 1
END_PAGE = 26


SOURCE_NAME = "Fattuta"
CATEGORY_NAME = "Food Cupboard"

SAVE_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Food_cupboard")
SAVE_DIR.mkdir(parents=True, exist_ok=True)

D1_OUTPUT_FILE = str(SAVE_DIR / "fattuta_d1_master_food_cupboard.xlsx")
D1_CHECKPOINT_FILE = str(SAVE_DIR / "fattuta_d1_food_cupboard_checkpoint.xlsx")

FETCH_PRODUCT_PAGE_FOR_BARCODE = True

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
}

BRANDS = [
    "Nestle",
    "Nestlé",
    "Maggi",
    "Knoor",
    "Heinz",
    "Halwani",
    "Abu Auf",
    "Al Doha",
    "Regina",
    "El Maleka",
    "Italiano",
    "Barilla",
    "Bella",
    "Crystal",
    "Qaddoura",
    "Sun",
    "Gardenia",
    "California Garden",
    "Kiri",
    "President",
    "La Vache Qui Rit",
    "Nescafe",
    "Nescafé",
    "Lipton",
    "Ahmad Tea",
    "El Arousa",
    "Abu Kass",
    "Indomie",
    "Kraft",
    "Tabasco",
    "Sriracha",
    "Del Monte",
    "Farm Frites",
    "Rana",
    "Dobella",
    "Misr Cafe",
    "Zait",
    "Afia",
    "Slay",
    "Rotana",
]

MANUFACTURERS = {
    "Nestle": "Nestlé",
    "Nestlé": "Nestlé",
    "Maggi": "Nestlé (Maggi)",
    "Nescafe": "Nestlé (Nescafé)",
    "Nescafé": "Nestlé (Nescafé)",
    "Knoor": "Unilever (Knorr)",
    "Lipton": "Lipton Teas and Infusions",
    "Heinz": "The Kraft Heinz Company",
    "Kraft": "The Kraft Heinz Company",
    "Halwani": "Halwani Bros.",
    "Abu Auf": "Abu Auf",
    "Al Doha": "Al Doha",
    "Regina": "Regina",
    "El Maleka": "El Maleka",
    "Italiano": "Italiano",
    "Barilla": "Barilla Group",
    "Bella": "Bella",
    "Crystal": "Arman Group (Crystal)",
    "Afia": "Savola Foods (Afia)",
    "Qaddoura": "Qaddoura",
    "California Garden": "California Garden",
    "President": "Lactalis (Président)",
    "Kiri": "Bel Group (Kiri)",
    "La Vache Qui Rit": "Bel Group",
    "Ahmad Tea": "Ahmad Tea",
    "El Arousa": "El Arousa",
    "Indomie": "Indofood / Indomie Egypt",
    "Del Monte": "Fresh Del Monte",
    "Misr Cafe": "Misr Cafe",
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
      r"(\d+(?:\.\d+)?\s*(?:kg|Kg|KG|g|gm|Gm|L|Liter|Litres|ml|Ml|pcs|pack))\b",
      name,
      re.IGNORECASE,
  )
  if not m:
    return "-"
  val = m.group(1).strip()
  val = re.sub(r"\b(Liter|Litres)\b", "L", val, flags=re.IGNORECASE)
  val = re.sub(r"\b(Kg|KG)\b", "kg", val)
  val = re.sub(r"\b(Gm|gm)\b", "g", val)
  val = re.sub(r"\bMl\b", "ml", val)
  return val


def extract_brand(name: str) -> str:
  lower_name = name.lower()
  for b in sorted(BRANDS, key=len, reverse=True):
    if re.search(r"\b" + re.escape(b.lower()) + r"\b", lower_name):
      if b.lower() in ("nestle", "nestlé"):
        return "Nestlé"
      if b.lower() in ("nescafe", "nescafé"):
        return "Nescafé"
      return b
  first_word = name.split()[0] if name.split() else ""
  return "" if re.fullmatch(r"[\d.,]+", first_word) else first_word


def extract_package(name: str, size: str) -> str:
  n = name.lower()
  if "jar" in n:
    return "Jar"
  if "pouch" in n or "sachet" in n:
    return "Pouch / Sachet"
  if "box" in n or "pack" in n:
    return "Box / Pack"
  if "can" in n or "tin" in n:
    return "Can / Tin"
  if "bottle" in n:
    return "Bottle"
  if "bag" in n:
    return "Bag"
  if size != "-":
    return "Standard Pack"
  return "-"


def extract_variant(name: str, brand: str) -> str:
  cleaned = name
  if brand:
    cleaned = re.sub(
        r"\b" + re.escape(brand) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  for word in [
      "Food Cupboard",
      "Food Product",
      "Pasta",
      "Rice",
      "Oil",
      "Sauce",
      "Spice",
      "Spices",
      "Can",
      "Tin",
      "Jar",
      "Box",
      "Pack",
      "Pouch",
      "Bag",
      "kg",
      "g",
      "L",
      "ml",
      "-",
  ]:
    cleaned = re.sub(
        r"\b" + re.escape(word) + r"\b", "", cleaned, flags=re.IGNORECASE
    )

  cleaned = re.sub(
      r"\d+(?:\.\d+)?\s*(?:kg|g|L|ml|pcs|pack)\b", "", cleaned, flags=re.IGNORECASE
  )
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

      if not rows:
        print(f"[D1 Page {page_num}/{END_PAGE}] No rows found, stopping early.")
        break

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
          time.sleep(0.9)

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


#=========================================================
#=========================================================
#=========================================================
#=========================================================
#=========================================================


#D2 #403 Normal scrapping ---


BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/food-cupboard"
START_PAGE = 1
END_PAGE = 26

OUTPUT_DIR = r"E:\Rev-DataScience\My_pro\RAW\Food_cupboard"
SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "requests_bs4_product_page"

D2_OUTPUT_FILE = os.path.join(OUTPUT_DIR, "fattuta_d2_food_cupboard_stores.xlsx")
D2_CHECKPOINT_FILE = os.path.join(OUTPUT_DIR, "fattuta_d2_food_cupboard_checkpoint.xlsx")
D2_PRODUCTS_CACHE = os.path.join(OUTPUT_DIR, "fattuta_d2_food_cupboard_products.json")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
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


def parse_listing_container_meta(container, page_url: str, page_num: int) -> dict | None:
  link = container.select_one('a[href*="/product/"]') or (
      container if container.name == "a" and "/product/" in container.get("href", "") else None
  )
  if not link or not link.has_attr("href"):
    return None

  product_url = urljoin(page_url, link["href"])
  text_blocks = [
      el.get_text(" ", strip=True)
      for el in container.find_all(["p", "span", "div", "td", "time"])
      if el.get_text(" ", strip=True)
  ]
  joined_text = " | ".join(dict.fromkeys(text_blocks))

  listing_lowest_price = None
  listing_unit_price = None
  listing_lowest_store = ""

  for block in text_blocks:
    low = block.lower()
    if "per " in low or "/ kg" in low or "/ lit" in low or "per lit" in low:
      if listing_unit_price is None:
        listing_unit_price = parse_float(block)
    elif "egp" in low and listing_lowest_price is None:
      listing_lowest_price = parse_float(block)

  known_stores = [
      "Carrefour", "Spinneys", "HyperOne", "Seoudi", "Fathalla",
      "El Fergany", "Panda", "Amazon Now", "Breadfast", "Kazyon",
      "Mahmoud Elfar", "Kheir Zaman", "Rabbit", "Zahran",
  ]
  for store_name in known_stores:
    if re.search(rf"\b{re.escape(store_name)}\b", joined_text, flags=re.IGNORECASE):
      listing_lowest_store = store_name
      break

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

  with requests.Session() as session:
    session.headers.update(HEADERS)

    for page_num in range(start_page, end_page + 1):
      page_url = build_page_url(base_url, page_num)
      try:
        resp = session.get(page_url, timeout=25)
        resp.raise_for_status()
        soup = bs4.BeautifulSoup(resp.text, "html.parser")

        containers = soup.select("article, li:has(a[href*='/product/']), table tbody tr")
        if not containers:
          containers = soup.select('a[href*="/product/"]')

        page_count = 0
        for el in containers:
          meta = parse_listing_container_meta(el, page_url, page_num)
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
    session: requests.Session,
    meta: dict,
    obs_start_idx: int,
    collected_date: str,
) -> list[dict]:
  resp = session.get(meta["product_url"], timeout=25)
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

    unit_price_val = None
    last_updated_raw = ""
    availability = ""

    if any(k in next_line.lower() for k in ("litre", "liter", "per kg", "100 g")):
      unit_price_val = parse_float(next_line)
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
        "unit_price_egp_litre": unit_price_val,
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
  os.makedirs(OUTPUT_DIR, exist_ok=True)

  products = collect_category_products(BASE_CATEGORY_URL, START_PAGE, END_PAGE)
  print(f"Total unique products for Food Cupboard D2: {len(products)}")

  all_obs = []
  done_urls = set()

  if os.path.exists(D2_CHECKPOINT_FILE):
    ckpt_df = pd.read_excel(D2_CHECKPOINT_FILE)
    all_obs = ckpt_df.to_dict("records")
    done_urls = set(ckpt_df["product_url"].dropna().unique())
    print(f"Resuming from checkpoint: {len(all_obs)} rows, {len(done_urls)} products done")

  obs_counter = len(all_obs) + 1
  collected_date = datetime.now().strftime("%d/%m/%Y")
  total = len(products)

  with requests.Session() as session:
    session.headers.update(HEADERS)

    for i, meta in enumerate(products, start=1):
      if meta["product_url"] in done_urls:
        continue

      try:
        obs_list = parse_product_page_observations(
            session, meta, obs_counter, collected_date
        )
        all_obs.extend(obs_list)
        obs_counter += len(obs_list)
        print(f"[{i}/{total}] (P{meta['category_page']}) OK - {len(obs_list)} stores")
      except Exception as e:
        print(f"[{i}/{total}] (P{meta['category_page']}) ERR - {meta['product_url']}: {e}")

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

  print(f"Food Cupboard D2 Done! Total rows: {len(df_d2)} -> {D2_OUTPUT_FILE}")
  return df_d2


if __name__ == "__main__":
  run_d2()



#====================================================
#====================================================
#====================================================
#====================================================
#====================================================

#Fixing session !




BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/food-cupboard"
SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "playwright_chromium_product_page"

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Food_cupboard")
D1_MASTER_FILE = OUTPUT_DIR / "fattuta_d1master.xlsx"
D1_CKPT_FILE = OUTPUT_DIR / "fattuta_d1_food_cupboard_checkpoint.xlsx"

CLEAN_D2_FILE = OUTPUT_DIR / "fattuta_d2_food_cupboard_stores_clean.xlsx"
PENDING_FILE = OUTPUT_DIR / "d2_pending_product_ids.xlsx"
CKPT_FILE = OUTPUT_DIR / "fattuta_d2_food_cupboard_checkpoint.xlsx"
ARCHIVE_DIR = OUTPUT_DIR / "archive_d2"

PW_PROFILE_DIR = Path(r"E:\Rev-DataScience\My_pro\pw_profile_fatuta")
CHROME_EXE_PATH: str | None = None
HEADLESS = False
BATCH_LIMIT = 50
MAX_ZERO_STORE_STREAK = 6

CHALLENGE_MARKERS = (
    "just a moment",
    "performing security verification",
    "checking your browser",
    "cf-browser-verification",
    "403 forbidden",
    "access denied",
)

SOFT_ERROR_MARKERS = (
    "try again",
    "something went wrong",
    "page not found",
    "basket left",
    "rate limit",
    "too many requests",
)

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


def build_product_url(pid: str, name: str, existing_url: str = "") -> str:
  if existing_url and existing_url.startswith("http"):
    return existing_url.strip()
  slug = re.sub(r"[^a-z0-9]+", "-", (name or "").lower()).strip("-")
  return (
      f"https://fattuta.com/eg/en/product/{slug}-{pid}"
      if slug
      else f"https://fattuta.com/eg/en/product/{pid}"
  )


def looks_like_block(text: str) -> bool:
  low = (text or "").lower()
  return any(marker in low for marker in CHALLENGE_MARKERS)


def looks_like_soft_error(lines: list[str]) -> bool:
  head = " ".join(lines[:25]).lower()
  has_product_signals = any(
      k in head for k in ("barcode:", "product prices across stores", "compare stores", "lowest price for ")
  )
  if has_product_signals:
    return False
  return any(marker in head for marker in SOFT_ERROR_MARKERS)


def wait_past_cloudflare(page, max_wait_sec: float = 25.0) -> bool:
  deadline = time.monotonic() + max_wait_sec
  while time.monotonic() < deadline:
    try:
      text = page.locator("body").inner_text(timeout=4000).lower()
    except Exception:
      text = ""
    if not looks_like_block(text) and len(text.strip()) > 120:
      return True
    page.wait_for_timeout(1200)
  return False


def fetch_page_text_and_html(page, url: str, retries: int = 2) -> tuple[str, str]:
  for attempt in range(1, retries + 1):
    try:
      page.goto(url, wait_until="domcontentloaded", timeout=40000)
      passed = wait_past_cloudflare(page, max_wait_sec=25.0)
      html = page.content()
      body_text = page.locator("body").inner_text(timeout=10000)

      if not passed or looks_like_block(body_text) or looks_like_block(html):
        wait = 15 * attempt + random.uniform(2, 6)
        print(f"[CF CHALLENGE] {url} -> waiting {wait:.1f}s (attempt {attempt})")
        time.sleep(wait)
        continue

      page.mouse.wheel(0, random.randint(600, 1100))
      page.wait_for_timeout(random.randint(900, 1800))
      return page.content(), page.locator("body").inner_text(timeout=10000)
    except PlaywrightTimeoutError:
      if attempt == retries:
        raise
      time.sleep(5 * attempt)

  raise RuntimeError(f"Cloudflare challenge not cleared: {url}")


def extract_compare_unit_prices(lines: list[str]) -> dict[str, float]:
  unit_map: dict[str, float] = {}
  in_compare = False
  stop_markers = ("same shelf", "similar products", "you may also need", "your basket")
  unit_re = re.compile(r"^(?:kg|litre|liter|100\s*g)\s+([\d,.]+)\s*egp$", re.I)

  for idx, line in enumerate(lines):
    low = line.lower()
    if low == "compare stores":
      in_compare = True
      continue
    if in_compare and any(low.startswith(m) for m in stop_markers):
      break
    if not in_compare:
      continue

    m_unit = unit_re.match(line)
    if m_unit and idx >= 1:
      store_candidate = lines[idx - 1].strip()
      val = parse_float(m_unit.group(1))
      if val is not None and store_candidate not in unit_map:
        unit_map[store_candidate] = val
  return unit_map


def extract_store_rows(lines: list[str]) -> list[tuple[str, float, str]]:
  rows: list[tuple[str, float, str]] = []
  in_section = False
  stop_markers = (
      "compare stores",
      "prices in a table",
      "how much is ",
      "same shelf",
      "similar products",
      "your basket",
  )
  row_re = re.compile(r"^(.+?)\s*·\s*EGP\s*([\d,.]+)(?:\s*·\s*(.+))?$", re.I)

  for line in lines:
    low = line.lower()
    if low == "product prices across stores":
      in_section = True
      continue
    if in_section and any(low.startswith(m) for m in stop_markers):
      break
    if not in_section:
      continue

    m = row_re.match(line)
    if m:
      store = m.group(1).strip()
      price_egp = float(m.group(2).replace(",", ""))
      updated_raw = (m.group(3) or "").strip()
      rows.append((store, price_egp, updated_raw))

  if rows:
    return rows

  # Fallback: if section header wasn't matched, grab store rows before FAQ/related shelves
  for line in lines:
    low = line.lower()
    if any(low.startswith(m) for m in ("how much is ", "same shelf", "similar products", "your basket")):
      break
    m = row_re.match(line)
    if m and "egypt" not in m.group(1).lower():
      rows.append((m.group(1).strip(), float(m.group(2).replace(",", "")), (m.group(3) or "").strip()))
  return rows


def parse_product_obs(page, pid: str, url: str, collected_date: str) -> tuple[list[dict], bool]:
  html, body_text = fetch_page_text_and_html(page, url)
  soup = bs4.BeautifulSoup(html, "html.parser")
  lines = [
      line.strip()
      for line in (body_text or soup.get_text("\n")).splitlines()
      if line.strip()
  ]

  if looks_like_soft_error(lines):
    preview = " | ".join(lines[:6])
    return [], True if preview else True

  title = soup.find("h1").get_text(" ", strip=True) if soup.find("h1") else ""
  if not title:
    for idx, line in enumerate(lines):
      if line.lower().startswith("lowest price for ") and idx >= 1:
        title = lines[idx - 1]
        break

  barcode = ""
  for idx, line in enumerate(lines):
    low = line.lower()
    if low.startswith("barcode"):
      if ":" in line and line.split(":", 1)[1].strip():
        barcode = line.split(":", 1)[1].strip()
      elif idx + 1 < len(lines):
        barcode = lines[idx + 1]
      break

  store_rows = extract_store_rows(lines)
  unit_map = extract_compare_unit_prices(lines)

  low_body = "\n".join(lines).lower()
  avail = (
      "Out of stock"
      if "out of stock" in low_body
      else ("In stock" if "in stock" in low_body or "in stock now" in low_body else "")
  )

  obs = []
  for store, price_egp, updated_raw in store_rows:
    obs.append({
        "observation_id": "",
        "source_name": SOURCE_NAME,
        "source_product_id": pid,
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_map.get(store),
        "availability": avail,
        "last_updated_raw": updated_raw,
        "collected_at": collected_date,
        "category_page": "",
        "product_url": url,
        "collection_method": COLLECTION_METHOD,
        "source_category_listing_lowest_price": None,
        "source_category_listing_unit_price": None,
        "source_category_listing_lowest_store": "",
    })

  if not obs:
    print(f"  [DEBUG {pid}] head: {' | '.join(lines[:8])}")
  return obs, False


def load_d1_products() -> pd.DataFrame:
  for candidate in (D1_MASTER_FILE, D1_CKPT_FILE):
    if candidate.exists():
      df = pd.read_excel(candidate, dtype=str).fillna("")
      if "source_product_id" in df.columns and not df.empty:
        return df.drop_duplicates(subset=["source_product_id"], keep="first")
  raise FileNotFoundError(f"No D1 file found at {D1_MASTER_FILE} or {D1_CKPT_FILE}")


def main() -> None:
  OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
  ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
  PW_PROFILE_DIR.mkdir(parents=True, exist_ok=True)

  raw_d2 = OUTPUT_DIR / "fattuta_d2_food_cupboard_stores.xlsx"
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

  d1 = load_d1_products()
  covered = set(base_df["source_product_id"].astype(str).str.strip()) - {""}
  pending = d1[~d1["source_product_id"].isin(covered)].copy()
  pending.to_excel(PENDING_FILE, index=False)

  if pending.empty:
    print("All D1 Food Cupboard products are already covered in D2!")
  else:
    collected_date = datetime.now().strftime("%d/%m/%Y")
    new_rows = []
    zero_streak = 0

    launch_kwargs = {
        "user_data_dir": str(PW_PROFILE_DIR),
        "headless": HEADLESS,
        "locale": "en-US",
        "viewport": {"width": 1366, "height": 900},
        "args": ["--disable-blink-features=AutomationControlled"],
    }
    if CHROME_EXE_PATH:
      launch_kwargs["executable_path"] = CHROME_EXE_PATH

    with sync_playwright() as p:
      context = p.chromium.launch_persistent_context(**launch_kwargs)
      page = context.new_page()
      page.set_default_timeout(40000)

      try:
        page.goto(BASE_CATEGORY_URL, wait_until="domcontentloaded", timeout=40000)
        wait_past_cloudflare(page, max_wait_sec=30.0)
      except Exception as e:
        print(f"[WARN] Warmup failed: {e}")

      for idx_batch, (_, row) in enumerate(pending.head(BATCH_LIMIT).iterrows(), start=1):
        pid = str(row["source_product_id"]).strip()
        name = str(row.get("source_product_name", "")).strip()
        existing_url = str(row.get("product_url", "")).strip()
        url = build_product_url(pid, name, existing_url)
        try:
          obs, is_soft_err = parse_product_obs(page, pid, url, collected_date)
          if is_soft_err:
            zero_streak += 1
            print(f"[SOFT_ERR] {pid} -> 0 stores (streak={zero_streak})")
          else:
            new_rows.extend(obs)
            print(f"[OK] {pid} -> {len(obs)} stores")
            zero_streak = 0 if obs else (zero_streak + 1)

          if zero_streak >= MAX_ZERO_STORE_STREAK:
            print(f"Stopping early: {zero_streak} consecutive empty/error pages (likely soft rate-limit).")
            break
        except RuntimeError as e:
          print(f"[BLOCK/CF] {pid}: {e}")
          break
        except Exception as e:
          print(f"[ERR] {pid}: {e}")

        if idx_batch % 10 == 0 and new_rows:
          ckpt_df = pd.concat(
              [base_df, pd.DataFrame(new_rows, columns=D2_COLUMNS)],
              ignore_index=True,
          ).drop_duplicates(subset=["source_product_id", "store", "price_egp"], keep="first")
          ckpt_df.to_excel(CKPT_FILE, index=False)
          print(f"--- Checkpoint saved ({len(ckpt_df)} rows) ---")

        time.sleep(random.uniform(5.0, 9.5))

      context.close()

    if new_rows:
      base_df = pd.concat(
          [base_df, pd.DataFrame(new_rows, columns=D2_COLUMNS)],
          ignore_index=True,
      ).drop_duplicates(subset=["source_product_id", "store", "price_egp"], keep="first")

  base_df = base_df.reset_index(drop=True)
  base_df["observation_id"] = [f"OBS{i:06d}" for i in range(1, len(base_df) + 1)]
  base_df.to_excel(CLEAN_D2_FILE, index=False)

  for f in (raw_d2, CKPT_FILE):
    if f.exists():
      f.unlink()

  covered = set(base_df["source_product_id"].astype(str).str.strip()) - {""}
  pending_after = d1[~d1["source_product_id"].isin(covered)]
  pending_after.to_excel(PENDING_FILE, index=False)

  print(f"Clean D2 saved: {CLEAN_D2_FILE} ({len(base_df)} rows)")
  print(f"Remaining pending products: {len(pending_after)}")


if __name__ == "__main__":
  main()


#====================================================
#====================================================
#====================================================
#====================================================
#====================================================

# D2 50 by 50 page avoiding 403 err

BASE_CATEGORY_URL = "https://fattuta.com/eg/en/categories/food-cupboard"
SOURCE_NAME = "Fattuta"
COLLECTION_METHOD = "playwright_chromium_product_page"

OUTPUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Food_cupboard")
D1_MASTER_FILE = OUTPUT_DIR / "fattuta_d1master.xlsx"
D1_CKPT_FILE = OUTPUT_DIR / "fattuta_d1_food_cupboard_checkpoint.xlsx"

CLEAN_D2_FILE = OUTPUT_DIR / "fattuta_d2_food_cupboard_stores_clean.xlsx"
PENDING_FILE = OUTPUT_DIR / "d2_pending_product_ids.xlsx"
CKPT_FILE = OUTPUT_DIR / "fattuta_d2_food_cupboard_checkpoint.xlsx"
ARCHIVE_DIR = OUTPUT_DIR / "archive_d2"

PW_PROFILE_DIR = Path(r"E:\Rev-DataScience\My_pro\pw_profile_fatuta")
CHROME_EXE_PATH: str | None = None
HEADLESS = False
BATCH_LIMIT = 50

CHALLENGE_MARKERS = (
    "just a moment",
    "performing security verification",
    "checking your browser",
    "cf-browser-verification",
    "403 forbidden",
    "access denied",
)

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


def build_product_url(pid: str, name: str, existing_url: str = "") -> str:
  if existing_url and existing_url.startswith("http"):
    return existing_url.strip()
  slug = re.sub(r"[^a-z0-9]+", "-", (name or "").lower()).strip("-")
  return (
      f"https://fattuta.com/eg/en/product/{slug}-{pid}"
      if slug
      else f"https://fattuta.com/eg/en/product/{pid}"
  )


def looks_like_block(text: str) -> bool:
  low = (text or "").lower()
  return any(marker in low for marker in CHALLENGE_MARKERS)


def wait_past_cloudflare(page, max_wait_sec: float = 25.0) -> bool:
  deadline = time.monotonic() + max_wait_sec
  while time.monotonic() < deadline:
    try:
      text = page.locator("body").inner_text(timeout=4000).lower()
    except Exception:
      text = ""
    if not looks_like_block(text) and len(text.strip()) > 120:
      return True
    page.wait_for_timeout(1200)
  return False


def fetch_page_text_and_html(page, url: str, retries: int = 2) -> tuple[str, str]:
  for attempt in range(1, retries + 1):
    try:
      page.goto(url, wait_until="domcontentloaded", timeout=40000)
      passed = wait_past_cloudflare(page, max_wait_sec=25.0)
      html = page.content()
      body_text = page.locator("body").inner_text(timeout=10000)

      if not passed or looks_like_block(body_text) or looks_like_block(html):
        wait = 15 * attempt + random.uniform(2, 6)
        print(f"[CF CHALLENGE] {url} -> waiting {wait:.1f}s (attempt {attempt})")
        time.sleep(wait)
        continue

      page.mouse.wheel(0, random.randint(600, 1100))
      page.wait_for_timeout(random.randint(900, 1800))
      return page.content(), page.locator("body").inner_text(timeout=10000)
    except PlaywrightTimeoutError:
      if attempt == retries:
        raise
      time.sleep(5 * attempt)

  raise RuntimeError(f"Cloudflare challenge not cleared: {url}")


def extract_compare_unit_prices(lines: list[str]) -> dict[str, float]:
  """Maps store name -> unit price from Compare stores section (scoped before related shelves)."""
  unit_map: dict[str, float] = {}
  in_compare = False
  stop_markers = (
      "same shelf",
      "similar products",
      "you may also need",
      "your basket",
  )
  unit_re = re.compile(r"^(?:kg|litre|liter|100\s*g)\s+([\d,.]+)\s*egp$", re.I)

  for idx, line in enumerate(lines):
    low = line.lower()
    if low == "compare stores":
      in_compare = True
      continue
    if in_compare and any(low.startswith(m) for m in stop_markers):
      break
    if not in_compare:
      continue

    m_unit = unit_re.match(line)
    if m_unit and idx >= 1:
      store_candidate = lines[idx - 1].strip()
      val = parse_float(m_unit.group(1))
      if val is not None and store_candidate not in unit_map:
        unit_map[store_candidate] = val

  return unit_map


def extract_store_rows(lines: list[str]) -> list[tuple[str, float, str]]:
  """Extracts (store, price_egp, last_updated_raw) from 'Product prices across stores'."""
  rows: list[tuple[str, float, str]] = []
  in_section = False
  stop_markers = (
      "compare stores",
      "prices in a table",
      "how much is ",
      "same shelf",
      "similar products",
  )
  row_re = re.compile(
      r"^(.+?)\s*·\s*EGP\s*([\d,.]+)(?:\s*·\s*(.+))?$", re.I
  )

  for line in lines:
    low = line.lower()
    if low == "product prices across stores":
      in_section = True
      continue
    if in_section and any(low.startswith(m) for m in stop_markers):
      break
    if not in_section:
      continue

    m = row_re.match(line)
    if m:
      store = m.group(1).strip()
      price_egp = float(m.group(2).replace(",", ""))
      updated_raw = (m.group(3) or "").strip()
      rows.append((store, price_egp, updated_raw))

  return rows


def parse_product_obs(
    page, pid: str, url: str, collected_date: str
) -> list[dict]:
  html, body_text = fetch_page_text_and_html(page, url)
  soup = bs4.BeautifulSoup(html, "html.parser")

  lines = [
      line.strip()
      for line in (body_text or soup.get_text("\n")).splitlines()
      if line.strip()
  ]

  title = soup.find("h1").get_text(" ", strip=True) if soup.find("h1") else ""
  if not title:
    for idx, line in enumerate(lines):
      if line.lower().startswith("lowest price for ") and idx >= 1:
        title = lines[idx - 1]
        break

  barcode = ""
  for idx, line in enumerate(lines):
    low = line.lower()
    if low.startswith("barcode"):
      if ":" in line and line.split(":", 1)[1].strip():
        barcode = line.split(":", 1)[1].strip()
      elif idx + 1 < len(lines):
        barcode = lines[idx + 1]
      break

  store_rows = extract_store_rows(lines)
  unit_map = extract_compare_unit_prices(lines)

  low_body = "\n".join(lines).lower()
  avail = (
      "Out of stock"
      if "out of stock" in low_body
      else ("In stock" if "in stock" in low_body or "in stock now" in low_body else "")
  )

  obs = []
  for store, price_egp, updated_raw in store_rows:
    obs.append({
        "observation_id": "",
        "source_name": SOURCE_NAME,
        "source_product_id": pid,
        "source_barcode": barcode,
        "product_name": title,
        "store": store,
        "price_egp": price_egp,
        "unit_price_egp_litre": unit_map.get(store),
        "availability": avail,
        "last_updated_raw": updated_raw,
        "collected_at": collected_date,
        "category_page": "",
        "product_url": url,
        "collection_method": COLLECTION_METHOD,
        "source_category_listing_lowest_price": None,
        "source_category_listing_unit_price": None,
        "source_category_listing_lowest_store": "",
    })
  return obs


def load_d1_products() -> pd.DataFrame:
  for candidate in (D1_MASTER_FILE, D1_CKPT_FILE):
    if candidate.exists():
      df = pd.read_excel(candidate, dtype=str).fillna("")
      if "source_product_id" in df.columns and not df.empty:
        return df.drop_duplicates(subset=["source_product_id"], keep="first")
  raise FileNotFoundError(
      f"No D1 file found at {D1_MASTER_FILE} or {D1_CKPT_FILE}"
  )


def main() -> None:
  OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
  ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
  PW_PROFILE_DIR.mkdir(parents=True, exist_ok=True)

  raw_d2 = OUTPUT_DIR / "fattuta_d2_food_cupboard_stores.xlsx"
  frames = []
  for f in (CLEAN_D2_FILE, raw_d2, CKPT_FILE):
    if f.exists():
      if f != CLEAN_D2_FILE:
        shutil.copy2(f, ARCHIVE_DIR / f.name)
      frames.append(pd.read_excel(f, dtype=str).fillna(""))

  base_df = (
      pd.concat(frames, ignore_index=True)
      if frames
      else pd.DataFrame(columns=D2_COLUMNS)
  )
  for c in D2_COLUMNS:
    if c not in base_df.columns:
      base_df[c] = ""
  base_df = base_df[D2_COLUMNS].drop_duplicates(
      subset=["source_product_id", "store", "price_egp"], keep="first"
  )

  d1 = load_d1_products()
  covered = set(base_df["source_product_id"].astype(str).str.strip()) - {""}
  pending = d1[~d1["source_product_id"].isin(covered)].copy()
  pending.to_excel(PENDING_FILE, index=False)

  if pending.empty:
    print("All D1 Food Cupboard products are already covered in D2!")
  else:
    collected_date = datetime.now().strftime("%d/%m/%Y")
    new_rows = []
    streak_blocked = 0

    launch_kwargs = {
        "user_data_dir": str(PW_PROFILE_DIR),
        "headless": HEADLESS,
        "locale": "en-US",
        "viewport": {"width": 1366, "height": 900},
        "args": ["--disable-blink-features=AutomationControlled"],
    }
    if CHROME_EXE_PATH:
      launch_kwargs["executable_path"] = CHROME_EXE_PATH

    with sync_playwright() as p:
      context = p.chromium.launch_persistent_context(**launch_kwargs)
      page = context.new_page()
      page.set_default_timeout(40000)

      try:
        page.goto(
            BASE_CATEGORY_URL, wait_until="domcontentloaded", timeout=40000
        )
        if not wait_past_cloudflare(page, max_wait_sec=35.0):
          print("[MANUAL CHECK] ..")
          wait_past_cloudflare(page, max_wait_sec=25.0)
      except Exception as e:
        print(f"[WARN] Warmup failed: {e}")

      for idx_batch, (_, row) in enumerate(
          pending.head(BATCH_LIMIT).iterrows(), start=1
      ):
        pid = str(row["source_product_id"]).strip()
        name = str(row.get("source_product_name", "")).strip()
        existing_url = str(row.get("product_url", "")).strip()
        url = build_product_url(pid, name, existing_url)
        try:
          obs = parse_product_obs(page, pid, url, collected_date)
          new_rows.extend(obs)
          streak_blocked = 0
          print(f"[OK] {pid} -> {len(obs)} stores")
        except RuntimeError as e:
          print(f"[BLOCK/CF] {pid}: {e}")
          streak_blocked += 1
          if streak_blocked >= 3:
            print("Stopping batch early due to repeated Cloudflare block.")
            break
        except Exception as e:
          print(f"[ERR] {pid}: {e}")

        if idx_batch % 10 == 0 and new_rows:
          ckpt_df = pd.concat(
              [base_df, pd.DataFrame(new_rows, columns=D2_COLUMNS)],
              ignore_index=True,
          ).drop_duplicates(
              subset=["source_product_id", "store", "price_egp"], keep="first"
          )
          ckpt_df.to_excel(CKPT_FILE, index=False)
          print(f"--- Playwright Checkpoint saved ({len(ckpt_df)} rows) ---")

        time.sleep(random.uniform(4.5, 8.5))

      context.close()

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

  covered = set(base_df["source_product_id"].astype(str).str.strip()) - {""}
  pending_after = d1[~d1["source_product_id"].isin(covered)]
  pending_after.to_excel(PENDING_FILE, index=False)

  print(f"Clean D2 saved: {CLEAN_D2_FILE} ({len(base_df)} rows)")
  print(f"Remaining pending products: {len(pending_after)}")


if __name__ == "__main__":
  main()



#============================================================
#============================================================
#============================================================
#============================================================


BASE_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\Food_cupboard")
D2_FILE = BASE_DIR / "fattuta_d2_food_cupboard_stores_clean.xlsx"
PENDING_FILE = BASE_DIR / "d2_pending_product_ids.xlsx"

d2 = pd.read_excel(D2_FILE)
pending = pd.read_excel(PENDING_FILE, dtype=str).fillna("")

print("=== D2 Summary ===")
print("Rows:", len(d2))
print("Unique products:", d2["source_product_id"].nunique())
print("Unique stores:", d2["store"].nunique())
print("Missing price_egp:", d2["price_egp"].isna().sum())
print("Missing unit_price_egp_litre:", d2["unit_price_egp_litre"].isna().sum())
print("Missing barcode:", (d2["source_barcode"].fillna("").str.strip() == "").sum())

print("\nTop 10 stores by observations:")
print(d2["store"].value_counts().head(10))

print("\n=== Pending Audit ===")
print("Pending count:", len(pending))
if "product_url" in pending.columns:
  empty_urls = (pending["product_url"].str.strip() == "").sum()
  print("Pending without product_url:", empty_urls)
if "source_product_id" in pending.columns:
  dup_pids = pending["source_product_id"].duplicated().sum()
  print("Duplicate IDs in pending:", dup_pids)



#=====================================
#=====================================
#=====================================
#=====================================
#=====================================
