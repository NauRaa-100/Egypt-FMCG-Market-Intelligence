

from pathlib import Path
import pandas as pd

OUT_DIR = Path(r"E:\Rev-DataScience\My_pro\RAW\benchmark")
OUT_DIR.mkdir(parents=True, exist_ok=True)

raw_rows = [
    ("Eggs", "EGP / piece", 4.64, 6.72, 9.66, 0.52),
    ("Salt", "EGP / 250g", 2.75, 6.74, 21.50, 0.87),
    ("Vermicelli", "EGP / 250g", 7.49, 12.25, 23.72, 0.68),
    ("Tomato Paste", "EGP / 250g", 15.79, 26.52, 38.51, 0.59),
    ("Sugar", "EGP / kg", 27.50, 32.73, 42.99, 0.36),
    ("Egyptian Rice", "EGP / kg", 23.50, 35.00, 48.00, 0.51),
    ("Wheat Flour", "EGP / kg", 24.95, 35.95, 50.95, 0.51),
    ("Onions", "EGP / kg", 28.32, 38.99, 58.00, 0.51),
    ("Tomatoes", "EGP / kg", 27.95, 44.50, 71.95, 0.61),
    ("Potatoes", "EGP / kg", 34.99, 47.99, 98.75, 0.65),
    ("Pasta", "EGP / kg", 28.95, 48.99, 139.92, 0.79),
    ("Full Cream Milk", "EGP / liter", 40.00, 54.44, 96.46, 0.59),
    ("Fava Beans", "EGP / kg", 39.88, 56.81, 137.90, 0.71),
    ("Cucumbers", "EGP / kg", 29.95, 57.95, 93.98, 0.68),
    ("Black Tea", "EGP / 250g", 44.95, 67.38, 203.25, 0.78),
    ("Lentils", "EGP / kg", 57.98, 113.75, 151.90, 0.62),
    ("Sunflower Oil", "EGP / liter", 95.64, 119.99, 144.75, 0.34),
    ("Vegetable Ghee", "EGP / kg", 114.00, 135.30, 157.00, 0.27),
    ("Chickpeas", "EGP / kg", 77.50, 140.90, 245.98, 0.68),
    ("Corn Oil", "EGP / liter", 104.32, 148.14, 185.00, 0.44),
    ("Chicken Pane", "EGP / kg", 166.24, 279.99, 550.00, 0.70),
    ("Beef Cubes", "EGP / kg", 430.00, 479.98, 529.95, 0.19),
]

d1_bench = pd.DataFrame(
    raw_rows,
    columns=["product", "unit", "lowest_egp", "median_egp", "highest_egp", "spread_ratio"],
)
d1_bench["benchmark_id"] = [f"BM{i:03d}" for i in range(1, len(d1_bench) + 1)]
d1_bench["source_type"] = "market_index_benchmark"
d1_bench["stores_scope"] = "Carrefour, HyperOne, Mahmoud Elfar, Metro, Seoudi, Spinneys"
d1_bench["abs_spread_egp"] = d1_bench["highest_egp"] - d1_bench["lowest_egp"]

d2_bench_long = d1_bench.melt(
    id_vars=["benchmark_id", "product", "unit", "source_type", "stores_scope"],
    value_vars=["lowest_egp", "median_egp", "highest_egp"],
    var_name="price_metric",
    value_name="price_egp",
)

d1_bench.to_excel(OUT_DIR / "benchmark_d1_commodities.xlsx", index=False)
d2_bench_long.to_excel(OUT_DIR / "benchmark_d2_metrics_long.xlsx", index=False)
print("Saved D1:", len(d1_bench), "| Saved D2-long:", len(d2_bench_long))
