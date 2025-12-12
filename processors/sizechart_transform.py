import pandas as pd
import json
from typing import List

from utils.uniques import unique_preserve_order


def create_pivot_from_size_df(size_df: pd.DataFrame, style_col_size: str, size_columns_to_merge: List[str]) -> pd.DataFrame:
    """
    Takes the size DataFrame and returns a pivot where each style id is a row
    and size columns contain JSON lists of unique values (same logic as original script).
    """
    # melt
    long = size_df.melt(id_vars=[style_col_size], value_vars=size_columns_to_merge,
                        var_name="col_name", value_name="value")

    # clean values vectorized
    long["value"] = long["value"].astype(str).str.strip()
    invalid = long["value"].isin(["", "nan", "none", "na"])
    long = long[~invalid]

    if long.empty:
        return pd.DataFrame()

    # group and aggregate lists (preserve order)
    grouped = (
        long.groupby([style_col_size, "col_name"])['value']
        .apply(lambda s: json.dumps(unique_preserve_order(list(s)), ensure_ascii=False))
        .reset_index()
    )

    # pivot into columns
    pivot = grouped.pivot(index=style_col_size, columns='col_name', values='value')

    return pivot
