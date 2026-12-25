# ==============================================================================
# ============== CLEAN & BRIDGE PIPELINE (FINAL_FOR_ANALYSIS) ==================
# ==============================================================================

from datetime import date
import os
from pathlib import Path
import re
import shutil
import numpy as np
import pandas as pd

BASE_PROC = Path(os.environ.get("FMCG_OUT_DIR", r"E:\Rev-DataScience\My_pro\PROCESSED"))
ARCH_DIR = BASE_PROC / "_archive_intermediates"
FINAL_DIR = BASE_PROC / "FINAL_FOR_ANALYSIS"

ARCH_DIR.mkdir(parents=True, exist_ok=True)
FINAL_DIR.mkdir(parents=True, exist_ok=True)

RULES = [
    ("rice", ["rice", "أرز", "ارز"]),
    ("sugar", ["sugar", "سكر"]),
    ("flour", ["flour", "دقيق"]),
    ("pasta", ["pasta", "spaghetti", "penne", "lasagna", "مكرونة", "مكرونه", "vermicelli"]),
    ("oil", ["oil", "زيت"]),
    ("ghee", ["ghee", "سمن"]),
    ("milk", ["milk", "لبن"]),
    ("eggs", ["egg", "بيض"]),
    ("fava_beans", ["fava", "فول"]),
    ("lentils", ["lentil", "عدس"]),
    ("tomato_paste", ["tomato paste", "صلصة", "صلصه"]),
    ("salt", ["salt", "ملح"]),
    ("tea", ["tea", "شاي"]),
    ("tuna", ["tuna", "تونة", "تونه"]),
    ("chicken", ["chicken", "دجاج", "فراخ"]),
    ("beef", ["beef", "لحم", "لحمة"]),
]

CORE = [
    "rice", "sugar", "flour", "pasta", "oil", "ghee",
    "milk", "fava_beans", "lentils", "tomato_paste", "tuna",
]

BASKET_KG = {
    "rice": 6.0,
    "pasta": 4.0,
    "flour": 3.0,
    "sugar": 2.0,
    "oil": 2.0,
    "fava_beans": 2.0,
    "lentils": 1.0,
}

DRINK_PAT = r"\b(?:cola|pepsi|7up|sprite|soda|carbonated|drink|juice|water|sparkling)\b"
MEAL_PAT = r"\b(?:meal|gelato|ice cream|mochi|pudding|mombar|meatballs|shawarma|burger|pizza|lasagna|nuggets)\b"
SEAFOOD_PAT = r"\b(?:fesikh|mullet|herring|sardine|anchovy|salmon|shrimp|crab)\b"
SUBSTITUTE_PAT = r"\b(?:substitute|stevia|zero calories|sweetener)\b"


def map_commodity(text: str) -> str:
    t = str(text).lower()
    for canon, kws in RULES:
        if any(k in t for k in kws):
            return canon
    return "other"


def extract_num(series: pd.Series) -> pd.Series:
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.extract(r"(\d+(?:\.\d+)?)", expand=False)
    )
    return pd.to_numeric(cleaned, errors="coerce")


def extract_qty_kg_or_l(text: str) -> float:
    t = str(text).lower()
    for pat, div in [
        (r"(\d+(?:\.\d+)?)\s*(?:kg|k\b|كجم)", 1.0),
        (r"(\d+(?:\.\d+)?)\s*(?:g|gm|جم)\b", 1000.0),
        (r"(\d+(?:\.\d+)?)\s*(?:l|litre|liter|لتر)\b", 1.0),
        (r"(\d+(?:\.\d+)?)\s*(?:ml|مل)\b", 1000.0),
    ]:
        m = re.search(pat, t)
        if m:
            return float(m.group(1)) / div
    return np.nan


def iqr_ratio(s: pd.Series) -> float:
    s = pd.to_numeric(s, errors="coerce").dropna()
    if len(s) < 3 or s.median() == 0:
        return np.nan
    return float((s.quantile(0.75) - s.quantile(0.25)) / s.median())


# 1) Load masters
d1 = pd.read_csv(BASE_PROC / "master_d1_products.csv", low_memory=False)
d2 = pd.read_csv(BASE_PROC / "master_d2_observations.csv", low_memory=False)
ref = pd.read_csv(BASE_PROC / "master_reference_benchmarks.csv", low_memory=False)

d1 = d1.drop(columns=[c for c in d1.columns if d1[c].isna().all()])
d2 = d2.drop(columns=[c for c in d2.columns if d2[c].isna().all()])

d1 = d1.rename(columns={"source_product_id": "product_id"})
d2 = d2.rename(columns={"observation_id": "obs_id", "source_product_id": "product_id"})

# 2) Audit & price cleaning
audit_rows = []
def add_metric(name, value):
    audit_rows.append({"check_name": name, "value": value})

add_metric("d1_rows_raw", len(d1))
add_metric("d2_rows_raw", len(d2))
if "product_id" in d1.columns:
    add_metric("d1_unique_product_id", int(d1["product_id"].nunique(dropna=True)))
    add_metric("d1_dup_product_id", int(d1["product_id"].duplicated().sum()))
if "obs_id" in d2.columns:
    add_metric("d2_unique_obs_id", int(d2["obs_id"].nunique(dropna=True)))
    add_metric("d2_dup_obs_id", int(d2["obs_id"].duplicated().sum()))

p_col = "price_egp" if "price_egp" in d2.columns else "price_num"
d2["price_clean_egp"] = extract_num(d2[p_col]) if p_col in d2.columns else np.nan
bad_mask = d2["price_clean_egp"].isna() | (d2["price_clean_egp"] <= 0)
add_metric("d2_bad_price_rows", int(bad_mask.sum()))
d2[bad_mask].to_csv(BASE_PROC / "audit_bad_prices_d2.csv", index=False, encoding="utf-8-sig")
d2_clean = d2[~bad_mask].copy()

for col in ["store", "brand", "category", "source_folder"]:
    if col in d1.columns:
        d1[col] = d1[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    if col in d2_clean.columns:
        d2_clean[col] = d2_clean[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)

# 3) Keys & snapshot_date normalization
d1["uid_product"] = (
    d1["source_folder"].astype(str).str.strip().str.lower()
    + "::"
    + d1["product_id"].astype(str).str.strip().str.upper()
)
d2_clean["uid_product"] = (
    d2_clean["source_folder"].astype(str).str.strip().str.lower()
    + "::"
    + d2_clean["product_id"].astype(str).str.strip().str.upper()
)

d1_dedup = d1.drop_duplicates(subset=["uid_product"], keep="first").copy()
orphans_df = d2_clean[~d2_clean["uid_product"].isin(d1_dedup["uid_product"])][
    [c for c in ["uid_product", "product_name", "store", "source_folder"] if c in d2_clean.columns]
].drop_duplicates()
orphans_df.to_csv(BASE_PROC / "audit_d2_orphans_review.csv", index=False, encoding="utf-8-sig")
add_metric("real_orphan_uid_products_in_d2", int(len(orphans_df)))

fallback_snap = (
    str(d2_clean["snapshot_date"].dropna().iloc[0])
    if "snapshot_date" in d2_clean.columns and d2_clean["snapshot_date"].notna().any()
    else date.today().isoformat()
)
date_raw = d2_clean.get("collected_at", pd.Series("", index=d2_clean.index)).fillna(
    d2_clean.get("last_updated_raw", "")
).astype(str).str.strip()
date_norm = (
    date_raw.str.replace("today", fallback_snap, case=False, regex=False)
    .str.replace(r"\b(\d{1,2})\s+December\b", r"\1/12/2026", case=True, regex=True)
)
d2_clean["obs_date_clean"] = pd.to_datetime(date_norm, errors="coerce", dayfirst=True)
if "snapshot_date" not in d2_clean.columns:
    d2_clean["snapshot_date"] = fallback_snap
else:
    d2_clean["snapshot_date"] = d2_clean["snapshot_date"].fillna(fallback_snap)

# 4) Commodity bridge & unit normalization
name_col_d1 = "source_product_name" if "source_product_name" in d1_dedup.columns else "product_name"
bridge_d1 = d1_dedup[["uid_product", "source_folder"]].drop_duplicates().copy()
bridge_d1["raw_name"] = bridge_d1["uid_product"].map(
    d1_dedup.groupby("uid_product")[name_col_d1].first()
) if name_col_d1 in d1_dedup.columns else ""
bridge_d1["canonical_commodity"] = bridge_d1["raw_name"].apply(map_commodity)
bridge_d1.to_csv(BASE_PROC / "bridge_d1_commodities.csv", index=False, encoding="utf-8-sig")

d2_mapped = d2_clean.merge(
    bridge_d1[["uid_product", "canonical_commodity"]].drop_duplicates("uid_product"),
    on="uid_product",
    how="left",
)
d2_mapped["canonical_commodity"] = d2_mapped["canonical_commodity"].fillna("other")

name_col_d2 = "product_name" if "product_name" in d2_mapped.columns else "source_product_name"
d2_mapped["pack_qty_norm"] = d2_mapped[name_col_d2].apply(extract_qty_kg_or_l)
d2_mapped["retail_unit_price_norm"] = np.where(
    d2_mapped["pack_qty_norm"] >= 0.05,
    d2_mapped["price_clean_egp"] / d2_mapped["pack_qty_norm"],
    np.nan,
)

# Reference normalization
ref_base_name = (
    ref["product_name"].fillna(ref["product"])
    if {"product_name", "product"}.issubset(ref.columns)
    else ref.get("product_name", ref.get("product", pd.Series("", index=ref.index)))
)
ref_clean = ref.copy()
ref_clean["canonical_commodity"] = pd.Series(ref_base_name, index=ref.index).apply(map_commodity)
ref_name_l = pd.Series(ref_base_name, index=ref.index).astype(str).str.lower()
ref_clean.loc[
    (ref_clean["canonical_commodity"] == "chicken") & ref_name_l.str.contains("مرقة|bouillon|cube", regex=True),
    "canonical_commodity",
] = "bouillon_excluded"
ref_clean["pricing_tier"] = ref_clean.get("pricing_tier", pd.Series("unlabeled", index=ref.index)).fillna("unlabeled")
ref_price_col = "price_mid_egp" if "price_mid_egp" in ref_clean.columns else "median_egp"
ref_qty = pd.to_numeric(ref_clean.get("unit_qty"), errors="coerce")
ref_basis = ref_clean.get("unit_basis", pd.Series("", index=ref_clean.index)).astype(str).str.lower()
ref_clean["ref_unit_price_norm"] = np.where(
    ref_basis.isin(["kg", "l"]) & (ref_qty > 0),
    pd.to_numeric(ref_clean[ref_price_col], errors="coerce") / ref_qty,
    np.nan,
)

retail_norm = (
    d2_mapped[d2_mapped["canonical_commodity"].isin(CORE)]
    .groupby("canonical_commodity", as_index=False)
    .agg(
        obs_count=("retail_unit_price_norm", "count"),
        retail_median_per_kg_l=("retail_unit_price_norm", "median"),
    )
)
ref_norm = (
    ref_clean[
        ref_clean["canonical_commodity"].isin(CORE)
        & ref_clean["pricing_tier"].isin(["subsidized_ration", "free_market_retail"])
    ]
    .groupby(["canonical_commodity", "pricing_tier"], as_index=False)
    .agg(ref_median_per_kg_l=("ref_unit_price_norm", "median"))
    .pivot(index="canonical_commodity", columns="pricing_tier", values="ref_median_per_kg_l")
    .reset_index()
)
bridge_norm = retail_norm.merge(ref_norm, on="canonical_commodity", how="left")
if {"retail_median_per_kg_l", "subsidized_ration"}.issubset(bridge_norm.columns):
    bridge_norm["gap_vs_ration_pct"] = (
        ((bridge_norm["retail_median_per_kg_l"] - bridge_norm["subsidized_ration"]) / bridge_norm["subsidized_ration"]) * 100
    ).round(1)
bridge_norm.to_csv(BASE_PROC / "bridge_commodity_normalized.csv", index=False, encoding="utf-8-sig")
d2_mapped.to_csv(BASE_PROC / "d2_unit_normalized.csv", index=False, encoding="utf-8-sig")

# 5) KPIs
global_median = d2_mapped["price_clean_egp"].median()
store_kpi = (
    d2_mapped.groupby("store", dropna=False, as_index=False)
    .agg(
        obs_count=("price_clean_egp", "count"),
        unique_products=("uid_product", "nunique"),
        median_price_egp=("price_clean_egp", "median"),
        mean_unit_price_norm=("retail_unit_price_norm", "mean"),
    )
)
store_kpi["spi_vs_global_median"] = (store_kpi["median_price_egp"] / global_median).round(3)
store_kpi = store_kpi.sort_values("obs_count", ascending=False)
store_kpi.to_csv(BASE_PROC / "kpi_store_spi.csv", index=False, encoding="utf-8-sig")

disp_kpi = (
    d2_mapped[d2_mapped["canonical_commodity"] != "other"]
    .groupby("canonical_commodity", as_index=False)
    .agg(
        obs_count=("retail_unit_price_norm", "count"),
        stores_covered=("store", "nunique"),
        median_unit_egp=("retail_unit_price_norm", "median"),
        iqr_ratio=("retail_unit_price_norm", iqr_ratio),
    )
)
disp_kpi.to_csv(BASE_PROC / "kpi_commodity_dispersion.csv", index=False, encoding="utf-8-sig")

price_map = bridge_norm.set_index("canonical_commodity")
basket_rows = []
for item, qty in BASKET_KG.items():
    if item in price_map.index:
        r_p = price_map.loc[item, "retail_median_per_kg_l"]
        sub_p = price_map.loc[item, "subsidized_ration"] if "subsidized_ration" in price_map.columns else np.nan
        fm_p = price_map.loc[item, "free_market_retail"] if "free_market_retail" in price_map.columns else np.nan
        basket_rows.append({
            "commodity": item,
            "qty_kg_l": qty,
            "retail_cost_egp": qty * r_p if pd.notna(r_p) else np.nan,
            "free_market_cost_egp": qty * fm_p if pd.notna(fm_p) else np.nan,
            "ration_cost_egp": qty * sub_p if pd.notna(sub_p) else np.nan,
        })
pd.DataFrame(basket_rows).to_csv(BASE_PROC / "kpi_monthly_basket.csv", index=False, encoding="utf-8-sig")

# 6) Multipack & semantic decontamination tags -> d2_audit_tagged.csv
names_l = d2_mapped[name_col_d2].fillna("").astype(str).str.lower()
mult_num = pd.to_numeric(
    names_l.str.extract(r"(?:\bx|×|\*)\s*(\d+(?:\.\d+)?)\b", expand=False),
    errors="coerce",
).fillna(1.0)
mult_num = mult_num.where((mult_num >= 1) & (mult_num <= 48), 1.0)

d2_mapped["pack_mult_detected"] = mult_num
d2_mapped["pack_qty_adj"] = d2_mapped["pack_qty_norm"] * d2_mapped["pack_mult_detected"]
d2_mapped["retail_unit_price_adj"] = np.where(
    d2_mapped["pack_qty_adj"] >= 0.05,
    d2_mapped["price_clean_egp"] / d2_mapped["pack_qty_adj"],
    np.nan,
)

flag = pd.Series("clean", index=d2_mapped.index)
flag = np.where((d2_mapped["canonical_commodity"] == "sugar") & names_l.str.contains(DRINK_PAT, regex=True), "false_positive_drink", flag)
flag = np.where((d2_mapped["canonical_commodity"] == "sugar") & names_l.str.contains(SUBSTITUTE_PAT, regex=True), "specialty_sweetener", flag)
flag = np.where((d2_mapped["canonical_commodity"] == "rice") & names_l.str.contains(MEAL_PAT, regex=True), "false_positive_ready_meal", flag)
flag = np.where((d2_mapped["canonical_commodity"] == "salt") & names_l.str.contains(MEAL_PAT, regex=True), "false_positive_dessert", flag)
flag = np.where((d2_mapped["canonical_commodity"] == "salt") & names_l.str.contains(SEAFOOD_PAT, regex=True), "false_positive_seafood", flag)

d2_mapped["bridge_quality_flag"] = flag
d2_mapped["is_clean_commodity_bench"] = (
    (d2_mapped["canonical_commodity"] != "other")
    & (~pd.Series(flag, index=d2_mapped.index).str.startswith("false_positive_"))
    & d2_mapped["retail_unit_price_adj"].notna()
)

pd.DataFrame(audit_rows).to_csv(BASE_PROC / "audit_summary.csv", index=False, encoding="utf-8-sig")
d2_mapped.to_csv(FINAL_DIR / "d2_audit_tagged.csv", index=False, encoding="utf-8-sig")

# 7) Top-4 dispersion review
targets = ["sugar", "ghee", "rice", "salt"]
sub = d2_mapped[d2_mapped["canonical_commodity"].isin(targets)].dropna(subset=["retail_unit_price_norm"]).copy()
review_out = []
for _, g in sub.groupby("canonical_commodity"):
    q1, q3 = g["retail_unit_price_norm"].quantile([0.25, 0.75])
    iqr = q3 - q1
    flagged = g[(g["retail_unit_price_norm"] < q1 - 1.5 * iqr) | (g["retail_unit_price_norm"] > q3 + 1.5 * iqr)].copy()
    flagged["review_flag"] = "iqr_outlier_check"
    review_out.append(flagged)
if review_out:
    pd.concat(review_out, ignore_index=True).to_csv(
        FINAL_DIR / "audit_top4_dispersion_review.csv", index=False, encoding="utf-8-sig"
    )

# 8) Promote finals & archive intermediates
keep_final = [
    "d2_modeled.csv",
    "d2_unit_normalized.csv",
    "bridge_commodity_normalized.csv",
    "kpi_store_spi.csv",
    "kpi_commodity_dispersion.csv",
    "kpi_monthly_basket.csv",
    "model_price_anomalies.csv",
    "model_subsidy_shock_simulation.csv",
    "audit_summary.csv",
]
for name in keep_final:
    src = BASE_PROC / name
    if src.exists():
        shutil.copy2(src, FINAL_DIR / name)

intermediates = [
    "audit_bad_prices_d2.csv",
    "audit_d2_orphans_review.csv",
    "bridge_d1_commodities.csv",
    "d2_unit_normalized.csv",
    "kpi_store_spi.csv",
    "kpi_commodity_dispersion.csv",
    "kpi_monthly_basket.csv",
    "audit_summary.csv",
]
for name in intermediates:
    src = BASE_PROC / name
    if src.exists():
        shutil.move(str(src), str(ARCH_DIR / name))

print("FINAL_FOR_ANALYSIS ready:", sorted(f.name for f in FINAL_DIR.iterdir()))
print("Flag counts:\n", d2_mapped["bridge_quality_flag"].value_counts().to_string())


