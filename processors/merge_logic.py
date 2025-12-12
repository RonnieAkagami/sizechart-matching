import pandas as pd
from typing import List


def merge_pivot_into_products(prod_df: pd.DataFrame, pivot_df: pd.DataFrame,
                              size_columns_to_merge: List[str], style_col_prod: str) -> pd.DataFrame:
    """
    Merge pivot into prod_df by style id (style_col_prod). Follows exact combine_first logic
    from the original script (keep existing prod values unless pivot has a non-null value).
    """
    merged = prod_df.merge(pivot_df, on=style_col_prod, how="outer", suffixes=("", "_new"))

    for col in size_columns_to_merge:
        newcol = col + "_new"
        if newcol in merged.columns:
            merged[col] = merged[newcol].combine_first(merged[col])
            merged.drop(columns=[newcol], inplace=True)

    return merged
