import pandas as pd
import math
import os

# -------------------------
# INPUT & OUTPUT PATH
# -------------------------
input_excel = r"C:\1DS\Slack\vn reupload111.xlsx"
output_folder = r"C:\1DS\output_folder\Splited_and_CSV_files\VN_reupload11"
rows_per_file = 6500

# Create output folder if not exists
os.makedirs(output_folder, exist_ok=True)

# -------------------------
# READ EXCEL EXACTLY AS IS
# -------------------------
df = pd.read_excel(input_excel, engine="openpyxl", dtype=str)  

# Convert all values to string so nothing changes in formatting
df = df.fillna("")

# -------------------------
# CALCULATE NUMBER OF FILES
# -------------------------
total_rows = len(df)
num_files = math.ceil(total_rows / rows_per_file)

print(f"Total Rows: {total_rows}")
print(f"Files to create: {num_files}")

# -------------------------
# SPLIT AND SAVE AS CSV
# -------------------------
for i in range(num_files):
    start = i * rows_per_file
    end = start + rows_per_file
    chunk = df.iloc[start:end]

    output_csv = os.path.join(output_folder, f"VN_Part_{i+1}.csv")
    chunk.to_csv(output_csv, index=False, encoding="utf-8-sig")

    print(f"Saved: {output_csv}")

print("\nAll CSV files generated successfully!")
