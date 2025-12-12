import pandas as pd


def save_product_dfs_to_excel(product_dfs: dict, output_path):
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        for name, df in product_dfs.items():
            df.to_excel(writer, sheet_name=name, index=False)