#!/usr/bin/env python3
"""
merge_sizechart_prod_details_fastest_same_output.py

Same functionality and same output as your original script,
but heavily optimized for speed without changing logic.
"""

from pathlib import Path
import pandas as pd
import re
import json
import warnings
from tqdm import tqdm

# ---------- CONFIG ----------
SIZE_CHART_PATH = Path("Myntra-Product-Template-2025-12-12iB3M.xlsx")
PRODUCT_DETAILS_PATH = Path("Myntra-Product-Template-2025-12-12AbBP.xlsx")
OUTPUT_PATH = Path("Batch_5_12-12-2025.xlsx")

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ---------- Helper functions ----------
STYLE_PATTERNS = [re.compile(p, re.I) for p in [
    r"^style[_\s\-]?id$", r"styleid", r"style[_\s\-]?code", r"^sku$"
]]

def find_styleid_column(columns):
    for col in columns:
        s = str(col)
        for p in STYLE_PATTERNS:
            if p.search(s):
                return col
    for col in columns:
        low = str(col).lower()
        if 'style' in low and 'id' in low:
            return col
    return None

def find_brand_size_start(columns):
    for col in columns:
        s = str(col).lower()
        if "brand" in s and "size" in s:
            return col
    for col in columns:
        if "size" in str(col).lower():
            return col
    return None

def unique_preserve_order(seq):
    seen = set()
    out = []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out

# ---------- Load Workbooks ----------
if not SIZE_CHART_PATH.exists():
    raise FileNotFoundError(f"Size Chart file not found at {SIZE_CHART_PATH}")
if not PRODUCT_DETAILS_PATH.exists():
    raise FileNotFoundError(f"Product Details file not found at {PRODUCT_DETAILS_PATH}")

size_xl = pd.ExcelFile(SIZE_CHART_PATH, engine="openpyxl")
prod_xl = pd.ExcelFile(PRODUCT_DETAILS_PATH, engine="openpyxl")

size_sheets = size_xl.sheet_names
prod_sheets = prod_xl.sheet_names

product_dfs = {name: prod_xl.parse(name, dtype=str) for name in prod_sheets}

log = []

# ---------- PROCESS SHEETS FAST ----------
for sheet_name in tqdm(size_sheets, desc="Processing Sheets", ncols=90):

    if sheet_name not in prod_sheets:
        log.append(f"Skipped '{sheet_name}': not present in Product Details.")
        continue

    # read size sheet with dtype=str for speed
    size_df = size_xl.parse(sheet_name, dtype=str)
    prod_df = product_dfs[sheet_name]

    size_df.columns = [str(c) for c in size_df.columns]
    prod_df.columns = [str(c) for c in prod_df.columns]

    style_col_size = find_styleid_column(size_df.columns)
    style_col_prod = find_styleid_column(prod_df.columns)

    if style_col_size is None:
        log.append(f"Sheet '{sheet_name}': could not detect style id in Size Chart.")
        continue

    if style_col_prod is None:
        style_col_prod = style_col_size
        prod_df[style_col_prod] = pd.NA
        log.append(f"Sheet '{sheet_name}': Product Details missing style id; created '{style_col_prod}'.")

    brand_size_col = find_brand_size_start(size_df.columns)
    if brand_size_col is None:
        log.append(f"Sheet '{sheet_name}': no size column found. Skipping.")
        continue

    size_cols = list(size_df.columns)
    start_idx = size_cols.index(brand_size_col)
    size_columns_to_merge = size_cols[start_idx:]

    # ensure prod_df has brand_size_col
    if brand_size_col not in prod_df.columns:
        prod_df[brand_size_col] = pd.NA
        log.append(f"Sheet '{sheet_name}': created '{brand_size_col}' in Product Details.")

    # ensure all size columns exist in prod_df
    for col in size_columns_to_merge:
        if col not in prod_df.columns:
            prod_df[col] = pd.NA
            log.append(f"Sheet '{sheet_name}': inserted missing column '{col}'.")

    # ---------------- FAST AGGREGATION ----------------
    long = size_df.melt(id_vars=[style_col_size], value_vars=size_columns_to_merge,
                        var_name="col_name", value_name="value")

    # clean values vectorized
    long["value"] = long["value"].astype(str).str.strip()
    invalid = long["value"].isin(["", "nan", "none", "na"])
    long = long[~invalid]

    if long.empty:
        log.append(f"Sheet '{sheet_name}': no valid size entries to merge.")
        continue

    # group and aggregate lists (same logic)
    grouped = (
        long.groupby([style_col_size, "col_name"])["value"]
        .apply(lambda s: json.dumps(unique_preserve_order(list(s)), ensure_ascii=False))
        .reset_index()
    )

    # pivot into columns (fast)
    pivot = grouped.pivot(index=style_col_size, columns="col_name", values="value")
    pivot.reset_index(inplace=True)
    pivot.rename(columns={style_col_size: style_col_prod}, inplace=True)

    # ---------------- FAST VECTOR MERGE (NO LOOPS) ----------------
    merged = prod_df.merge(pivot, on=style_col_prod, how="outer", suffixes=("", "_new"))

    # fill merged *_new columns
    for col in size_columns_to_merge:
        newcol = col + "_new"
        if newcol in merged.columns:
            merged[col] = merged[newcol].combine_first(merged[col])
            merged.drop(columns=newcol, inplace=True)

    product_dfs[sheet_name] = merged

    log.append(f"Sheet '{sheet_name}': merged {pivot.shape[0]} style ids.")

# ---------- SAVE FAST ----------
with pd.ExcelWriter(OUTPUT_PATH, engine="xlsxwriter") as writer:
    for name, df in product_dfs.items():
        df.to_excel(writer, sheet_name=name, index=False)

print("\nMerge complete!")
print("Output saved to:", OUTPUT_PATH)

print("\nSummary:")
for line in log:
    print("-", line)
