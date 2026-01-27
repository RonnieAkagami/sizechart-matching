#!/usr/bin/env python3
"""
merge_sizechart_productdetails_single_sheet.py

Final version:
• Aggregates size chart rows per styleId
• Merges ALL tabs into ONE sheet
• Canonical column mapping (case + whitespace insensitive)
• Union of all columns across tabs
• Size columns retained correctly
• Empty Excel cells instead of NaN
"""

from pathlib import Path
import pandas as pd
import re
import warnings
from tqdm import tqdm

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ---------------- CONFIG ----------------
SIZE_CHART_PATH = Path("sku.xlsx")
PRODUCT_DETAILS_PATH = Path("style.xlsx")
OUTPUT_PATH = Path("Batch_Merged_All_Tabs.xlsx")

EXCLUDE_SHEETS = {"masterdata"}

# ---------------- HELPERS ----------------
STYLE_PATTERNS = [
    re.compile(r"^style[_\s\-]?id$", re.I),
    re.compile(r"^sku$", re.I),
    re.compile(r"styleid", re.I),
]

def normalize_col(col: str) -> str:
    return re.sub(r"\s+", "", str(col).lower())

def find_style_col(columns):
    for c in columns:
        for p in STYLE_PATTERNS:
            if p.search(str(c)):
                return c
    return None

def find_brand_size_start(columns):
    for c in columns:
        s = str(c).lower()
        if "brand" in s and "size" in s:
            return c
    for c in columns:
        if "size" in str(c).lower():
            return c
    return None

def aggregate_list(series):
    vals = (
        series.dropna()
        .astype(str)
        .str.strip()
        .replace({"": None, "nan": None, "none": None})
        .dropna()
        .unique()
    )
    return ",".join(vals) if len(vals) else None

# ---------------- LOAD FILES ----------------
size_xl = pd.ExcelFile(SIZE_CHART_PATH, engine="openpyxl")
prod_xl = pd.ExcelFile(PRODUCT_DETAILS_PATH, engine="openpyxl")

size_sheets = [s for s in size_xl.sheet_names if s not in EXCLUDE_SHEETS]
prod_sheets = set(prod_xl.sheet_names)

# Canonical column registry
canonical_cols = {}     # normalized -> canonical name
ordered_columns = []    # final column order

final_dfs = []

# ---------------- PROCESS EACH TAB ----------------
for sheet in tqdm(size_sheets, desc="Processing Sheets", ncols=90):

    size_df = size_xl.parse(sheet, dtype=str)
    prod_df = (
        prod_xl.parse(sheet, dtype=str)
        if sheet in prod_sheets
        else pd.DataFrame()
        
    )

    size_df.columns = [str(c) for c in size_df.columns]
    prod_df.columns = [str(c) for c in prod_df.columns]

    style_size = find_style_col(size_df.columns)
    style_prod = find_style_col(prod_df.columns) if not prod_df.empty else None

    if style_size is None:
        continue

    # If product sheet missing → bootstrap
    if prod_df.empty:
        prod_df = pd.DataFrame({style_size: size_df[style_size].unique()})
        style_prod = style_size

    if style_prod is None:
        style_prod = style_size
        prod_df[style_prod] = prod_df.iloc[:, 0]

    # ---------- REGISTER PRODUCT COLUMNS ----------
    for col in prod_df.columns:
        key = normalize_col(col)
        if key not in canonical_cols:
            canonical_cols[key] = col
            ordered_columns.append(col)

    prod_df.rename(columns=lambda c: canonical_cols[normalize_col(c)], inplace=True)

    # ---------- SIZE AGGREGATION ----------
    brand_col = find_brand_size_start(size_df.columns)

    if brand_col:
        size_cols = size_df.columns[size_df.columns.get_loc(brand_col):]

        melted = size_df.melt(
            id_vars=[style_size],
            value_vars=size_cols,
            var_name="col",
            value_name="val",
        )

        aggregated = (
            melted.groupby([style_size, "col"])["val"]
            .apply(aggregate_list)
            .reset_index()
        )

        pivot = aggregated.pivot(
            index=style_size, columns="col", values="val"
        ).reset_index()

        pivot.rename(columns={style_size: style_prod}, inplace=True)

        # Merge size data
        prod_df = prod_df.merge(pivot, on=style_prod, how="outer")

        # ---------- REGISTER SIZE COLUMNS (FIX) ----------
        for col in pivot.columns:
            if col == style_prod:
                continue
            key = normalize_col(col)
            if key not in canonical_cols:
                canonical_cols[key] = col
                ordered_columns.append(col)

    final_dfs.append(prod_df)

# ---------------- FINAL UNION ----------------
final_df = pd.concat(final_dfs, ignore_index=True)

# Ensure all canonical columns exist
for col in ordered_columns:
    if col not in final_df.columns:
        final_df[col] = None

# Enforce deterministic column order
final_df = final_df[ordered_columns]

# Clean NaN only at export
final_df = final_df.where(pd.notnull(final_df), "")

# ---------------- SAVE ----------------
final_df.to_excel(OUTPUT_PATH, index=False, engine="xlsxwriter")

print("\nMerge complete.")
print(f"Total rows   : {len(final_df)}")
print(f"Total columns: {len(final_df.columns)}")
print("Output file  :", OUTPUT_PATH)
