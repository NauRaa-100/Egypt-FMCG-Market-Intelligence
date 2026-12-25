# ==============================================================================
# ==================== MAIN SCRIPT FOR MERGING & SNAPSHOTTING ==================
# ==============================================================================

from datetime import date, datetime
from pathlib import Path
import os
import re
import pandas as pd

BASE_RAW = Path(os.environ.get("FMCG_RAW_DIR", r"E:\Rev-DataScience\My_pro\RAW"))
OUT_DIR = Path(os.environ.get("FMCG_OUT_DIR", r"E:\Rev-DataScience\My_pro\PROCESSED"))
ARCHIVE_DIR = OUT_DIR / "_monthly_archives"

OUT_DIR.mkdir(parents=True, exist_ok=True)
ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

STANDARD_FOLDERS = [
    "frozen_food",
    "food_cupboard",
    "Dairy_cheeses_eggs",
    "Food_meat"
]

SNAPSHOT_DATE = date.today().isoformat()
RUN_TS = datetime.now().isoformat(timespec="seconds")

d1_list, d2_list = [], []

def clean_cols(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [re.sub(r"\W+", "_", str(c).strip().lower()).strip("_") for c in df.columns]
    return df

def parse_price_series(s: pd.Series) -> pd.Series:
    cleaned = (
        s.astype(str)
        .str.replace(",", "", regex=False)
        .str.extract(r"(\d+(?:\.\d+)?)", expand=False)
    )
    return pd.to_numeric(cleaned, errors="coerce")

for folder in STANDARD_FOLDERS:
    f_path = BASE_RAW / folder
    if not f_path.exists():
        print(f"[WARN] Folder not found: {f_path}")
        continue

    for file in sorted(f_path.iterdir()):
        if file.suffix.lower() not in {".xlsx", ".xls", ".csv", ".tsv"}:
            continue
        name_l = file.name.lower()
        if file.suffix.lower() in {".xlsx", ".xls"}:
            df = pd.read_excel(file)
        else:
            sep = "\t" if (file.suffix.lower() == ".tsv" or "d1" in name_l or "d2" in name_l) else ","
            df = pd.read_csv(file, sep=sep, low_memory=False)

        df = clean_cols(df)
        df["source_folder"] = folder
        df["source_file"] = file.name
        df["snapshot_date"] = SNAPSHOT_DATE

        if "d1" in name_l or "product" in name_l:
            d1_list.append(df)
        elif "d2" in name_l or "obs" in name_l:
            d2_list.append(df)

master_d1 = pd.concat(d1_list, ignore_index=True) if d1_list else pd.DataFrame()
master_d2 = pd.concat(d2_list, ignore_index=True) if d2_list else pd.DataFrame()

if not master_d1.empty:
    for col in ["brand", "store", "category"]:
        if col in master_d1.columns:
            master_d1[col] = master_d1[col].astype(str).str.strip().str.title()

if not master_d2.empty:
    for col in ["store", "category"]:
        if col in master_d2.columns:
            master_d2[col] = master_d2[col].astype(str).str.strip().str.title()

    price_col = next((c for c in ["price_egp", "price", "current_price"] if c in master_d2.columns), None)
    if price_col:
        master_d2["price_num"] = parse_price_series(master_d2[price_col])

    if "notes" in master_d2.columns:
        was_vals = master_d2["notes"].astype(str).str.extract(r"was\s+(\d+(?:\.\d+)?)", expand=False)
        master_d2["was_price_num"] = pd.to_numeric(was_vals, errors="coerce")
        valid_was = master_d2["was_price_num"] > 0
        master_d2["discount_pct"] = pd.NA
        master_d2.loc[valid_was, "discount_pct"] = (
            ((master_d2.loc[valid_was, "was_price_num"] - master_d2.loc[valid_was, "price_num"])
             / master_d2.loc[valid_was, "was_price_num"]) * 100
        ).round(2)

# ---------------- Reference Layers (يدعم medany و ميدانى) ----------------
ref_frames = []

bm_file = BASE_RAW / "benchmark" / "benchmark_d1_commodities.xlsx"
if bm_file.exists():
    bm = clean_cols(pd.read_excel(bm_file))
    bm["layer"] = "benchmark"
    bm["snapshot_date"] = SNAPSHOT_DATE
    ref_frames.append(bm)

for ws_folder in ["medany"]:
    ws_file = BASE_RAW / ws_folder / "wholesale_d2_snapshot.xlsx"
    if ws_file.exists():
        ws = clean_cols(pd.read_excel(ws_file))
        ws["layer"] = "wholesale"
        ws["snapshot_date"] = SNAPSHOT_DATE
        ref_frames.append(ws)
        break

mp_d1 = BASE_RAW / "marketPrice" / "reference_d1_master.xlsx"
mp_d2 = BASE_RAW / "marketPrice" / "reference_d2_observations.xlsx"
if mp_d1.exists() and mp_d2.exists():
    d1m = clean_cols(pd.read_excel(mp_d1))
    d2m = clean_cols(pd.read_excel(mp_d2))
    mp = d2m.merge(
        d1m[["ref_item_id", "unit_qty", "unit_basis"]].drop_duplicates(),
        on="ref_item_id",
        how="left",
    )
    mp["layer"] = "market_and_ration"
    mp["snapshot_date"] = SNAPSHOT_DATE
    ref_frames.append(mp)

master_ref = pd.concat(ref_frames, ignore_index=True) if ref_frames else pd.DataFrame()

# ---------------- حفظ اللقطة الحالية ----------------
master_d1.to_csv(OUT_DIR / "master_d1_products.csv", index=False, encoding="utf-8-sig")
master_d2.to_csv(OUT_DIR / "master_d2_observations.csv", index=False, encoding="utf-8-sig")
master_ref.to_csv(OUT_DIR / "master_reference_benchmarks.csv", index=False, encoding="utf-8-sig")

# ---------------- تراكم آمن في history_d2_snapshots.csv ----------------
hist_path = OUT_DIR / "history_d2_snapshots.csv"
schema_drift_cols = []

if not master_d2.empty:
    obs_key = master_d2["observation_id"] if "observation_id" in master_d2.columns else (
        master_d2["obs_id"] if "obs_id" in master_d2.columns else pd.Series(master_d2.index.astype(str), index=master_d2.index)
    )
    pid_key = master_d2["source_product_id"] if "source_product_id" in master_d2.columns else (
        master_d2["product_id"] if "product_id" in master_d2.columns else pd.Series("", index=master_d2.index)
    )
    master_d2["_snap_uid"] = (
        master_d2["snapshot_date"].astype(str) + "::"
        + master_d2["source_folder"].astype(str) + "::"
        + pid_key.astype(str) + "::"
        + obs_key.astype(str)
    )

    if hist_path.exists():
        hist_old = pd.read_csv(hist_path, low_memory=False)
        old_cols = set(hist_old.columns) - {"_snap_uid"}
        new_cols = set(master_d2.columns) - {"_snap_uid"}
        schema_drift_cols = sorted((new_cols - old_cols) | (old_cols - new_cols))
        if schema_drift_cols:
            print(f"[SCHEMA DRIFT] Columns changed vs history: {schema_drift_cols}")

        if "_snap_uid" in hist_old.columns:
            hist_old = hist_old[hist_old["snapshot_date"].astype(str) != SNAPSHOT_DATE]
        hist_all = pd.concat([hist_old, master_d2], ignore_index=True)
        hist_all = hist_all.drop_duplicates(subset=["_snap_uid"], keep="last")
    else:
        hist_all = master_d2.drop_duplicates(subset=["_snap_uid"], keep="last").copy()

    hist_all.to_csv(hist_path, index=False, encoding="utf-8-sig")

    # ---------------- أرشفة شهرية اختيارية (أول 3 أيام من الشهر أو فعّليها يدويًا) ----------------
    ENABLE_MONTHLY_ARCHIVE = date.today().day == 1
    if ENABLE_MONTHLY_ARCHIVE:
        month_tag = date.today().strftime("%Y-%m")
        archive_file = ARCHIVE_DIR / f"d2_snapshot_{month_tag}.csv"
        master_d2.drop(columns=["_snap_uid"], errors="ignore").to_csv(
            archive_file, index=False, encoding="utf-8-sig"
        )
        print(f"[ARCHIVE] Saved monthly snapshot: {archive_file}")

# ---------------- سجل التشغيل (Run Log) ----------------
log_path = OUT_DIR / "run_log.csv"
orphan_count = -1
if not master_d1.empty and not master_d2.empty:
    d1_pid = "source_product_id" if "source_product_id" in master_d1.columns else "product_id"
    d2_pid = "source_product_id" if "source_product_id" in master_d2.columns else "product_id"
    if d1_pid in master_d1.columns and d2_pid in master_d2.columns:
        orphan_count = len(set(master_d2[d2_pid].dropna()) - set(master_d1[d1_pid].dropna()))

log_row = pd.DataFrame([{
    "run_ts": RUN_TS,
    "snapshot_date": SNAPSHOT_DATE,
    "d1_rows": len(master_d1),
    "d2_rows": len(master_d2),
    "ref_rows": len(master_ref),
    "orphan_pids": orphan_count,
    "schema_drift_cols": ",".join(schema_drift_cols),
    "status": "OK",
}])
log_all = pd.concat([pd.read_csv(log_path), log_row], ignore_index=True) if log_path.exists() else log_row
log_all.to_csv(log_path, index=False, encoding="utf-8-sig")

# ---------------- Sanity Check ----------------
print("=== SANITY CHECK ===")
print("Snapshot date:", SNAPSHOT_DATE)
print("D1 rows:", len(master_d1), "| D2 rows:", len(master_d2), "| Ref rows:", len(master_ref))
if orphan_count >= 0:
    print("Orphan product_ids in D2:", orphan_count)
