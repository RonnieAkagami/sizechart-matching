from pathlib import Path
import pandas as pd


def load_size_workbook(path: Path) -> pd.ExcelFile:
    return pd.ExcelFile(path, engine="openpyxl")


def load_product_workbook(path: Path) -> pd.ExcelFile:
    return pd.ExcelFile(path, engine="openpyxl")


def load_product_dfs(prod_xl: pd.ExcelFile) -> dict:
    """Preload all product detail sheets as DataFrames with dtype=str for speed."""
    return {name: prod_xl.parse(name, dtype=str) for name in prod_xl.sheet_names}