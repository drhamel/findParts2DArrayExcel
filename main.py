import pandas as pd
from pathlib import Path

base_dir = Path(r"C:\Users\bzz5rb\Downloads\JStine")

gbp_path = base_dir / "GBP_V14.xlsx"
order_path = base_dir / "OrderData.xlsx"
output_path = base_dir / "PN_OLD_found_status.xlsx"

gbp_df = pd.read_excel(gbp_path, sheet_name="Sheet1", engine="openpyxl")
order_df = pd.read_excel(order_path, sheet_name=0, usecols="G:DF", engine="openpyxl")

order_values = pd.unique(order_df.values.ravel())
order_values = order_values[~pd.isna(order_values)]
order_values_str = set(str(v).strip() for v in order_values)

gbp_df["Found_bool"] = gbp_df["PN(OLD)"].apply(lambda x: str(x).strip() in order_values_str)
gbp_df["Found_flag"] = gbp_df["Found_bool"].map({True: "Yes", False: "No"})

gbp_df.to_excel(output_path, index=False)
print(f"Done.  Output saved to: {output_path}")
