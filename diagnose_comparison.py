"""
Diagnostic script to understand the data comparison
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

# Read Excel
print("Reading Excel file...")
excel_df = pd.read_excel('NC-Item Scope 2.xlsx')
excel_df.columns = excel_df.columns.str.strip()

column_mapping = {
    'Item #': 'Item',
    'Item Description': 'Item_Description',
    'Item Scope': 'Item_Scope'
}
excel_df.rename(columns=column_mapping, inplace=True)

print(f"Excel: {len(excel_df)} rows")
print(f"Excel columns: {list(excel_df.columns)}")
print("\nExcel sample:")
print(excel_df.head(10))
print("\nExcel data types:")
print(excel_df.dtypes)
print(f"\nExcel null counts:")
print(excel_df.isnull().sum())

# Read Database
print("\n" + "="*60)
print("Connecting to database...")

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

print(f"Database: {len(db_df)} rows")
print(f"Database columns: {list(db_df.columns)}")
print("\nDatabase sample:")
print(db_df.head(10))
print("\nDatabase data types:")
print(db_df.dtypes)
print(f"\nDatabase null counts:")
print(db_df.isnull().sum())

# Check for duplicates
print("\n" + "="*60)
print("Checking for duplicates...")
print(f"Excel duplicates (all columns): {excel_df.duplicated().sum()}")
print(f"Database duplicates (all columns): {db_df.duplicated().sum()}")

# Check unique values
print("\n" + "="*60)
print("Unique value counts:")
for col in ['Item', 'Item_Description', 'Item_Scope']:
    print(f"\n{col}:")
    print(f"  Excel unique: {excel_df[col].nunique()}")
    print(f"  Database unique: {db_df[col].nunique()}")

# Sample comparison - convert to string and check
print("\n" + "="*60)
print("String conversion test (first 5 rows):")
excel_test = excel_df[['Item', 'Item_Description', 'Item_Scope']].head().copy()
db_test = db_df[['Item', 'Item_Description', 'Item_Scope']].head().copy()

for col in ['Item', 'Item_Description', 'Item_Scope']:
    excel_test[col] = excel_test[col].astype(str)
    db_test[col] = db_test[col].astype(str)

print("\nExcel (as string):")
print(excel_test)
print("\nDatabase (as string):")
print(db_test)

# Check if Item column uniquely identifies rows
print("\n" + "="*60)
print("Checking if 'Item' column is a primary key...")
print(f"Excel: {len(excel_df)} total rows, {excel_df['Item'].nunique()} unique Items")
print(f"Database: {len(db_df)} total rows, {db_df['Item'].nunique()} unique Items")

# Find overlap based on Item column only
excel_items = set(excel_df['Item'].dropna().astype(str))
db_items = set(db_df['Item'].dropna().astype(str))

print(f"\nExcel unique Items: {len(excel_items)}")
print(f"Database unique Items: {len(db_items)}")
print(f"Items in both: {len(excel_items & db_items)}")
print(f"Items only in Excel: {len(excel_items - db_items)}")
print(f"Items only in Database: {len(db_items - excel_items)}")
