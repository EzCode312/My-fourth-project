import pandas as pd
from datetime import datetime
import os
import glob
import warnings

# === Suppress warnings ===
warnings.simplefilter(action='ignore', category=FutureWarning)
warnings.simplefilter(action='ignore', category=UserWarning)

# === Step 1: Detect latest CSV in Downloads ===
download_folder = os.path.expanduser("~/Downloads")
list_of_files = glob.glob(os.path.join(download_folder, "*.csv"))

if not list_of_files:
    print("No CSV files found in Downloads.")
    exit()

latest_file = max(list_of_files, key=os.path.getctime)
print(f"Latest CSV detected: {latest_file}")

# === Step 2: Read CSV with automatic delimiter detection ===
try:
    df = pd.read_csv(latest_file, sep=None, engine='python')
except Exception as e:
    print("Error reading CSV:", e)
    exit()

print("CSV Columns Detected:", list(df.columns))

# === Step 3: Clean numeric values ===
def clean_amount(x):
    if pd.isna(x):
        return 0
    x = str(x).replace(',', '').replace(' ', '')  # remove commas/spaces
    x = x.replace('£', '').replace('$', '')       # remove currency symbols
    try:
        return float(x)
    except:
        return 0

# === Step 4: Standardize DataFrame ===
clean_df = pd.DataFrame()

clean_df["Transaction Date"] = pd.to_datetime(df["Transaction Date"], errors='coerce', infer_datetime_format=True)
clean_df["Transaction Type"] = df["Transaction Type"]
clean_df["Sort Code"] = df["Sort Code"]
clean_df["Account Number"] = df["Account Number"]
clean_df["Transaction Description"] = df["Transaction Description"]

clean_df["Debit Amount"] = df["Debit Amount"].apply(clean_amount)
clean_df["Credit Amount"] = df["Credit Amount"].apply(clean_amount)
clean_df["Balance"] = df["Balance"].apply(clean_amount)

# === Step 5: Save cleaned Excel file ===
timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
excel_output = os.path.join(download_folder, f"bank_statement_clean_{timestamp}.xlsx")
clean_df.to_excel(excel_output, index=False)

print("Formatted Excel file saved successfully:")
print(f"- Excel: {excel_output}")
