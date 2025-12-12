"""
Orchestrator for the size chart -> product details merge pipeline.
This file imports pure functions from modules and runs the pipeline.
"""
from pathlib import Path
import warnings
from tqdm import tqdm

from config.settings import SIZE_CHART_PATH, PRODUCT_DETAILS_PATH, OUTPUT_PATH
from loaders.excel_loader import load_size_workbook, load_product_workbook, load_product_dfs
from processors.column_finders import find_styleid_column, find_brand_size_start
from processors.sizechart_transform import create_pivot_from_size_df
from processors.merge_logic import merge_pivot_into_products
from utils.logging_utils import PipelineLogger
from outputs.writer import save_product_dfs_to_excel

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


def main():
    # ---------- Load workbooks ----------
    if not SIZE_CHART_PATH.exists():
        raise FileNotFoundError(f"Size Chart file not found at {SIZE_CHART_PATH}")
    if not PRODUCT_DETAILS_PATH.exists():
        raise FileNotFoundError(f"Product Details file not found at {PRODUCT_DETAILS_PATH}")

    size_xl = load_size_workbook(SIZE_CHART_PATH)
    prod_xl = load_product_workbook(PRODUCT_DETAILS_PATH)

    size_sheets = size_xl.sheet_names
    prod_sheets = prod_xl.sheet_names

    # preload all product dfs for speed
    product_dfs = load_product_dfs(prod_xl)

    logger = PipelineLogger()

    # ---------- Process sheets ----------
    for sheet_name in tqdm(size_sheets, desc="Processing Sheets", ncols=90):
        if sheet_name not in prod_sheets:
            logger.log(f"Skipped '{sheet_name}': not present in Product Details.")
            continue

        size_df = size_xl.parse(sheet_name, dtype=str)
        prod_df = product_dfs[sheet_name]

        # normalize column names to strings
        size_df.columns = [str(c) for c in size_df.columns]
        prod_df.columns = [str(c) for c in prod_df.columns]

        style_col_size = find_styleid_column(size_df.columns)
        style_col_prod = find_styleid_column(prod_df.columns)

        if style_col_size is None:
            logger.log(f"Sheet '{sheet_name}': could not detect style id in Size Chart.")
            continue

        if style_col_prod is None:
            style_col_prod = style_col_size
            prod_df[style_col_prod] = prod_df.get(style_col_prod, prod_df.get(style_col_size, None))
            logger.log(f"Sheet '{sheet_name}': Product Details missing style id; created '{style_col_prod}'.")

        brand_size_col = find_brand_size_start(size_df.columns)
        if brand_size_col is None:
            logger.log(f"Sheet '{sheet_name}': no size column found. Skipping.")
            continue

        size_cols = list(size_df.columns)
        start_idx = size_cols.index(brand_size_col)
        size_columns_to_merge = size_cols[start_idx:]

        # ensure prod_df has brand_size_col
        if brand_size_col not in prod_df.columns:
            prod_df[brand_size_col] = pd_NA = None
            logger.log(f"Sheet '{sheet_name}': created '{brand_size_col}' in Product Details.")

        # ensure all size columns exist in prod_df
        for col in size_columns_to_merge:
            if col not in prod_df.columns:
                prod_df[col] = None
                logger.log(f"Sheet '{sheet_name}': inserted missing column '{col}'.")

        # ---------- Transform size sheet into pivot ----------
        pivot = create_pivot_from_size_df(size_df, style_col_size, size_columns_to_merge)

        if pivot is None or pivot.empty:
            logger.log(f"Sheet '{sheet_name}': no valid size entries to merge.")
            product_dfs[sheet_name] = prod_df
            continue

        # pivot has index named style_col_size; rename to style_col_prod for merge
        pivot = pivot.reset_index()
        pivot = pivot.rename(columns={style_col_size: style_col_prod})

        # ---------- Merge pivot into products ----------
        merged = merge_pivot_into_products(prod_df, pivot, size_columns_to_merge, style_col_prod)

        product_dfs[sheet_name] = merged

        logger.log(f"Sheet '{sheet_name}': merged {pivot.shape[0]} style ids.")

    # ---------- Save ----------
    save_product_dfs_to_excel(product_dfs, OUTPUT_PATH)

    # print summary
    print("\nMerge complete!")
    print("Output saved to:", OUTPUT_PATH)
    print("\nSummary:")
    for line in logger.get_messages():
        print("-", line)


if __name__ == "__main__":
    main()
