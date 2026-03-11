import pandas as pd
from openpyxl import Workbook
# -- This script to compare 2 lists stored in 2 separated excel files,
# - The result of comparison will be placed in the file name result that contains 3 column, only_in_a, only_in_b, in_both


# --- CONFIG ---
file_a = r"D:\Users\khda\Desktop\94801-200-000-tempBOM-Org.xlsx"
file_b = r"D:\Users\khda\Desktop\94801-200-000-tempBOM.xlsx"
key_column = "DRW"   # <-- change this to match your Excel header
output_excel = r"D:\Users\khda\Desktop\94801-200-000-SecondRm\Results.xlsx"

# --- READ FILES ---
df_a = pd.read_excel(file_a)
df_b = pd.read_excel(file_b)

# --- GET UNIQUE PARTS ---
set_a = set(df_a[key_column].dropna().astype(str))
set_b = set(df_b[key_column].dropna().astype(str))

only_in_a = sorted(list(set_a - set_b))
only_in_b = sorted(list(set_b - set_a))
in_both = sorted(list(set_a & set_b))

# --- CREATE OUTPUT DATAFRAME ---
data = [
    {"Part Number": p, "Status": "Only in A"} for p in only_in_a
] + [
    {"Part Number": p, "Status": "Only in B"} for p in only_in_b
] + [
    {"Part Number": p, "Status": "In Both"} for p in in_both
]

df_result = pd.DataFrame(data)
df_result.to_excel(output_excel, index=False)

print(f"✅ Comparison complete! Results saved to: {output_excel}")
