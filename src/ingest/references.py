
from pathlib import Path
import pandas as pd

OUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\marketPrice")
OUT_DIR.mkdir(parents=True, exist_ok=True)
COLLECTED_AT = "2026-12-20"

# 1) أسعار السوق الحر / الاسترشادية (تجزئة)
free_market = [
    ("السكر المعبأ", 1.0, "kg", 25.0, 25.0, "free_market_retail", COLLECTED_AT),
    ("الأرز المعبأ", 1.0, "kg", 25.0, 25.0, "free_market_retail", COLLECTED_AT),
    ("الدقيق المعبأ", 1.0, "kg", 20.0, 20.0, "free_market_retail", COLLECTED_AT),
    ("زيت الخليط", 0.7, "l", 50.0, 50.0, "free_market_retail", COLLECTED_AT),
    ("المكرونة", 0.35, "kg", 9.0, 9.0, "free_market_retail", COLLECTED_AT),
    ("الصلصة", 0.3, "kg", 14.0, 14.0, "free_market_retail", COLLECTED_AT),
    ("الشاي الناعم", 0.04, "kg", 5.0, 5.0, "free_market_retail", COLLECTED_AT),
    ("اللبن كامل الدسم", 1.0, "l", 44.0, 44.0, "free_market_retail", COLLECTED_AT),
    ("العدس الأصفر", 0.5, "kg", 22.5, 22.5, "free_market_retail", COLLECTED_AT),
    ("العدس بجبة", 0.5, "kg", 20.0, 20.0, "free_market_retail", COLLECTED_AT),
    ("الفول", 0.5, "kg", 16.5, 16.5, "free_market_retail", COLLECTED_AT),
    ("اللوبيا", 0.5, "kg", 26.5, 26.5, "free_market_retail", COLLECTED_AT),
    ("الخل بتركيز 5%", 0.9, "l", 10.0, 10.0, "free_market_retail", COLLECTED_AT),
    ("التونة المفتتة", 0.14, "kg", 24.0, 24.0, "free_market_retail", COLLECTED_AT),
    ("الملح", 0.3, "kg", 1.5, 1.5, "free_market_retail", COLLECTED_AT),
    ("المربى", 0.3, "kg", 20.0, 20.0, "free_market_retail", COLLECTED_AT),
    ("اللبن البودرة", 0.1, "kg", 25.0, 25.0, "free_market_retail", COLLECTED_AT),
    ("مرقة الدجاج", 8.0, "cube", 13.0, 13.0, "free_market_retail", COLLECTED_AT),
]

# 2) أسعار السلع التموينية المدعومة (أكتوبر 2026)
subsidized_oct = [
    ("السكر المعبأ", 1.0, "kg", 12.60, 12.60, "subsidized_ration", "2026-10-01"),
    ("زيت الخليط", 0.8, "l", 30.0, 30.0, "subsidized_ration", "2026-10-01"),
    ("المكرونة", 0.8, "kg", 17.0, 17.0, "subsidized_ration", "2026-10-01"),
    ("المكرونة", 0.4, "kg", 8.5, 8.5, "subsidized_ration", "2026-10-01"),
    ("الدقيق المعبأ", 1.0, "kg", 18.0, 18.0, "subsidized_ration", "2026-10-01"),
    ("الفول المعبأ", 0.5, "kg", 9.0, 9.0, "subsidized_ration", "2026-10-01"),
    ("العدس المجروش", 0.5, "kg", 21.0, 21.0, "subsidized_ration", "2026-10-01"),
    ("الشاي الناعم", 0.04, "kg", 5.0, 5.0, "subsidized_ration", "2026-10-01"),
    ("الصلصة", 0.3, "kg", 8.0, 8.0, "subsidized_ration", "2026-10-01"),
]

# 3) خضار وفاكهة (رينج سعري - يُفترض بالكيلو)
produce_ranges = [
    ("الطماطم", 1.0, "kg", 7.5, 12.5, "produce_range", COLLECTED_AT),
    ("البطاطس", 1.0, "kg", 12.0, 20.0, "produce_range", COLLECTED_AT),
    ("البصل الأبيض", 1.0, "kg", 14.0, 20.0, "produce_range", COLLECTED_AT),
    ("الكوسة", 1.0, "kg", 11.0, 25.0, "produce_range", COLLECTED_AT),
    ("الجزر", 1.0, "kg", 10.0, 20.0, "produce_range", COLLECTED_AT),
    ("الفاصوليا الخضراء", 1.0, "kg", 20.0, 35.0, "produce_range", COLLECTED_AT),
    ("الباذنجان", 1.0, "kg", 6.0, 12.0, "produce_range", COLLECTED_AT),
    ("الفلفل الرومي", 1.0, "kg", 8.0, 14.0, "produce_range", COLLECTED_AT),
    ("الفلفل الحامي", 1.0, "kg", 6.0, 12.0, "produce_range", COLLECTED_AT),
    ("الملوخية", 1.0, "kg", 6.0, 9.0, "produce_range", COLLECTED_AT),
    ("الخيار البلدي", 1.0, "kg", 8.0, 12.0, "produce_range", COLLECTED_AT),
    ("البرتقال أبو سرة", 1.0, "kg", 17.0, 25.0, "produce_range", COLLECTED_AT),
    ("الليمون البلدي", 1.0, "kg", 13.0, 25.0, "produce_range", COLLECTED_AT),
    ("المانجو البلدي", 1.0, "kg", 20.0, 35.0, "produce_range", COLLECTED_AT),
    ("التين البرشومي", 1.0, "kg", 25.0, 35.0, "produce_range", COLLECTED_AT),
    ("الكانتلوب", 1.0, "kg", 15.0, 20.0, "produce_range", COLLECTED_AT),
    ("الجوافة", 1.0, "kg", 17.0, 25.0, "produce_range", COLLECTED_AT),
    ("الرمان", 1.0, "kg", 15.0, 30.0, "produce_range", COLLECTED_AT),
    ("الكيوي", 1.0, "kg", 50.0, 200.0, "produce_range", COLLECTED_AT),
]

all_rows = free_market + subsidized_oct + produce_ranges

df = pd.DataFrame(
    all_rows,
    columns=[
        "product_name",
        "unit_qty",
        "unit_basis",
        "price_min_egp",
        "price_max_egp",
        "pricing_tier",
        "price_effective_date",
    ],
)

df["price_mid_egp"] = (df["price_min_egp"] + df["price_max_egp"]) / 2.0
df["unit_price_mid_egp"] = (df["price_mid_egp"] / df["unit_qty"]).round(2)
df["collected_at"] = COLLECTED_AT
df["ref_item_id"] = [f"REF{i:03d}" for i in range(1, len(df) + 1)]

d1_ref = df[[
    "ref_item_id",
    "product_name",
    "pricing_tier",
    "unit_qty",
    "unit_basis",
]].copy()

d2_ref = df[[
    "ref_item_id",
    "product_name",
    "pricing_tier",
    "price_effective_date",
    "collected_at",
    "price_min_egp",
    "price_max_egp",
    "price_mid_egp",
    "unit_price_mid_egp",
]].copy()

d1_file = OUT_DIR / "reference_d1_master.xlsx"
d2_file = OUT_DIR / "reference_d2_observations.xlsx"

d1_ref.to_excel(d1_file, index=False)

if d2_file.exists():
    old_d2 = pd.read_excel(d2_file)
    d2_combined = pd.concat([old_d2, d2_ref], ignore_index=True).drop_duplicates(
        subset=["ref_item_id", "price_effective_date", "collected_at"],
        keep="last",
    )
else:
    d2_combined = d2_ref

d2_combined.to_excel(d2_file, index=False)
print(f"D1 saved: {len(d1_ref)} items | D2 total rows: {len(d2_combined)}")
