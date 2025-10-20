"""
Generate a report of missing rows that will be inserted
"""

import os
import sys
import pandas as pd
import pyodbc
from dotenv import load_dotenv

# Set UTF-8 encoding for Windows console
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

load_dotenv()

print("="*60)
print("NC Item Scope - Missing Rows Report")
print("="*60)

# Read Excel
print("\nReading Excel file...")
excel_df = pd.read_excel('NC-Item Scope 2.xlsx')
excel_df.columns = excel_df.columns.str.strip()

column_mapping = {
    'Item #': 'Item',
    'Item Description': 'Item_Description',
    'Item Scope': 'Item_Scope'
}
excel_df.rename(columns=column_mapping, inplace=True)

# Strip whitespace from Item_Description
excel_df['Item_Description'] = excel_df['Item_Description'].str.strip()

print(f"✓ Loaded {len(excel_df)} rows from Excel")

# Connect to database
print("\nConnecting to database...")
server = os.getenv('DB_SERVER')
database = os.getenv('DB_DATABASE')
username = os.getenv('DB_USERNAME')
password = os.getenv('DB_PASSWORD')
driver = os.getenv('DB_DRIVER')

connection_string = (
    f"DRIVER={{{driver}}};"
    f"SERVER={server};"
    f"DATABASE={database};"
    f"UID={username};"
    f"PWD={password}"
)

connection = pyodbc.connect(connection_string)
db_df = pd.read_sql("SELECT * FROM nc_item_scope", connection)
connection.close()

# Strip whitespace from Item_Description
db_df['Item_Description'] = db_df['Item_Description'].str.strip()

print(f"✓ Loaded {len(db_df)} rows from database")

# Find missing rows
print("\nComparing data...")

# Remove duplicates from Excel
excel_clean = excel_df.drop_duplicates(subset=['Item_Description'], keep='first')
duplicates_removed = len(excel_df) - len(excel_clean)

# Get existing Item_Descriptions from database
existing_descriptions = set(db_df['Item_Description'].values)

# Find rows where Item_Description is not in the database
missing_mask = ~excel_clean['Item_Description'].isin(existing_descriptions)
missing_rows = excel_clean[missing_mask].copy()

print(f"\n✓ Found {len(missing_rows)} unique missing rows")
if duplicates_removed > 0:
    print(f"  ({duplicates_removed} duplicates were removed from Excel)")

# Generate summary report
print("\n" + "="*60)
print("SUMMARY")
print("="*60)
print(f"Total Excel rows:           {len(excel_df)}")
print(f"Duplicate rows in Excel:    {duplicates_removed}")
print(f"Unique Excel rows:          {len(excel_clean)}")
print(f"Current database rows:      {len(db_df)}")
print(f"Rows to be inserted:        {len(missing_rows)}")
print(f"Expected total after insert: {len(db_df) + len(missing_rows)}")

# Breakdown by Item_Scope
print("\n" + "="*60)
print("BREAKDOWN BY ITEM_SCOPE")
print("="*60)
scope_counts = missing_rows['Item_Scope'].value_counts().sort_index()
for scope, count in scope_counts.items():
    print(f"Item_Scope {scope}: {count} rows")

# Check for NULL items
null_items = missing_rows['Item'].isnull().sum()
print("\n" + "="*60)
print("NULL ITEMS")
print("="*60)
print(f"Missing rows with NULL Item field: {null_items} ({null_items/len(missing_rows)*100:.1f}%)")

# Save detailed report to CSV
output_file = "missing_rows_report.csv"
missing_rows.to_csv(output_file, index=False, encoding='utf-8-sig')
print("\n" + "="*60)
print(f"✓ Detailed report saved to: {output_file}")

# Display first 20 rows
print("\n" + "="*60)
print("PREVIEW - FIRST 20 MISSING ROWS")
print("="*60)
pd.set_option('display.max_columns', None)
pd.set_option('display.width', None)
pd.set_option('display.max_colwidth', 50)
print(missing_rows.head(20).to_string(index=False))

# Display last 20 rows
print("\n" + "="*60)
print("PREVIEW - LAST 20 MISSING ROWS")
print("="*60)
print(missing_rows.tail(20).to_string(index=False))

print("\n" + "="*60)
print("To insert these rows, run:")
print("  python nc_item_scope_processor.py --yes")
print("="*60)
