"""
NC Item Scope Processor
Reads records from Excel file and uploads missing rows to SupplyTigersDB
"""

import os
import sys
import argparse
import pandas as pd
import pyodbc
from dotenv import load_dotenv
from typing import List, Tuple

# Set UTF-8 encoding for Windows console
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')


class NCItemScopeProcessor:
    def __init__(self):
        """Initialize the processor and load environment variables"""
        load_dotenv()

        self.server = os.getenv('DB_SERVER')
        self.database = os.getenv('DB_DATABASE')
        self.username = os.getenv('DB_USERNAME')
        self.password = os.getenv('DB_PASSWORD')
        self.driver = os.getenv('DB_DRIVER', 'ODBC Driver 17 for SQL Server')
        self.excel_file = os.getenv('EXCEL_FILE', 'NC-Item Scope 2.xlsx')
        self.table_name = os.getenv('TABLE_NAME', 'nc_item_scope')

        self.connection = None
        self.cursor = None

        self._validate_config()

    def _validate_config(self):
        """Validate that all required configuration is present"""
        required_vars = ['DB_SERVER', 'DB_DATABASE', 'DB_USERNAME', 'DB_PASSWORD']
        missing = [var for var in required_vars if not os.getenv(var)]

        if missing:
            raise ValueError(
                f"Missing required environment variables: {', '.join(missing)}\n"
                f"Please create a .env file based on .env.template"
            )

        if not os.path.exists(self.excel_file):
            raise FileNotFoundError(f"Excel file not found: {self.excel_file}")

    def connect(self):
        """Establish database connection"""
        try:
            connection_string = (
                f"DRIVER={{{self.driver}}};"
                f"SERVER={self.server};"
                f"DATABASE={self.database};"
                f"UID={self.username};"
                f"PWD={self.password}"
            )

            print(f"Connecting to {self.server}/{self.database}...")
            self.connection = pyodbc.connect(connection_string)
            self.cursor = self.connection.cursor()
            print("✓ Database connection established")

        except pyodbc.Error as e:
            raise ConnectionError(f"Failed to connect to database: {str(e)}")

    def disconnect(self):
        """Close database connection"""
        if self.cursor:
            self.cursor.close()
        if self.connection:
            self.connection.close()
        print("✓ Database connection closed")

    def read_excel_file(self) -> pd.DataFrame:
        """Read the Excel file and return as DataFrame"""
        print(f"\nReading Excel file: {self.excel_file}...")
        df = pd.read_excel(self.excel_file)

        # Clean column names (remove extra spaces, special characters)
        df.columns = df.columns.str.strip()

        print(f"✓ Loaded {len(df)} rows from Excel")
        print(f"  Original columns: {', '.join(df.columns.tolist())}")

        # Map Excel column names to database column names
        column_mapping = {
            'Item #': 'Item',
            'Item Description': 'Item_Description',
            'Item Scope': 'Item_Scope'
        }

        df.rename(columns=column_mapping, inplace=True)

        # Strip whitespace from Item_Description to avoid false mismatches
        df['Item_Description'] = df['Item_Description'].str.strip()

        print(f"  Mapped to: {', '.join(df.columns.tolist())}")

        return df

    def get_table_structure(self) -> List[str]:
        """Get the table column names from the database"""
        query = f"""
        SELECT COLUMN_NAME
        FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_NAME = '{self.table_name}'
        ORDER BY ORDINAL_POSITION
        """

        self.cursor.execute(query)
        columns = [row[0] for row in self.cursor.fetchall()]

        if not columns:
            raise ValueError(f"Table '{self.table_name}' not found or has no columns")

        print(f"\n✓ Table structure retrieved")
        print(f"  Database columns: {', '.join(columns)}")

        return columns

    def read_existing_rows(self, columns: List[str]) -> pd.DataFrame:
        """Read all existing rows from the database table"""
        print(f"\nReading existing rows from table '{self.table_name}'...")

        query = f"SELECT * FROM {self.table_name}"
        df = pd.read_sql(query, self.connection)

        # Strip whitespace from Item_Description for consistent comparison
        df['Item_Description'] = df['Item_Description'].str.strip()

        print(f"✓ Loaded {len(df)} existing rows from database")

        return df

    def find_missing_rows(self, excel_df: pd.DataFrame, db_df: pd.DataFrame) -> pd.DataFrame:
        """Find rows in Excel that are not in the database"""
        print("\nComparing Excel data with database records...")

        # Use Item_Description as the unique key for comparison
        # since Item column has many NULLs and Item_Description is unique
        key_column = 'Item_Description'

        print(f"  Using '{key_column}' as unique identifier")
        print(f"  Excel rows: {len(excel_df)}")
        print(f"  Database rows: {len(db_df)}")

        # Remove duplicates from Excel data first
        excel_clean = excel_df.drop_duplicates(subset=[key_column], keep='first')
        duplicates_removed = len(excel_df) - len(excel_clean)
        if duplicates_removed > 0:
            print(f"  Removed {duplicates_removed} duplicate rows from Excel")

        # Get existing Item_Descriptions from database
        existing_descriptions = set(db_df[key_column].values)

        # Find rows where Item_Description is not in the database
        missing_mask = ~excel_clean[key_column].isin(existing_descriptions)
        missing_rows = excel_clean[missing_mask].copy()

        print(f"✓ Found {len(missing_rows)} missing rows to insert")

        return missing_rows

    def insert_rows(self, missing_rows: pd.DataFrame, columns: List[str]):
        """Insert missing rows into the database"""
        if len(missing_rows) == 0:
            print("\nNo rows to insert. Database is up to date!")
            return

        print(f"\nInserting {len(missing_rows)} rows into '{self.table_name}'...")

        # Filter to only include columns that exist in the database
        columns_to_insert = [col for col in columns if col in missing_rows.columns]
        missing_rows_filtered = missing_rows[columns_to_insert]

        # Build the INSERT query
        placeholders = ', '.join(['?' for _ in columns_to_insert])
        column_names = ', '.join([f"[{col}]" for col in columns_to_insert])
        query = f"INSERT INTO {self.table_name} ({column_names}) VALUES ({placeholders})"

        # Insert rows in batches
        batch_size = 100
        total_inserted = 0

        try:
            for i in range(0, len(missing_rows_filtered), batch_size):
                batch = missing_rows_filtered.iloc[i:i+batch_size]

                for _, row in batch.iterrows():
                    values = [None if pd.isna(val) else val for val in row.values]
                    self.cursor.execute(query, values)
                    total_inserted += 1

                self.connection.commit()
                print(f"  Inserted {min(i+batch_size, len(missing_rows_filtered))}/{len(missing_rows_filtered)} rows...")

            print(f"✓ Successfully inserted {total_inserted} rows")

        except Exception as e:
            self.connection.rollback()
            raise Exception(f"Error inserting rows: {str(e)}")

    def process(self, auto_confirm=False):
        """Main processing method"""
        try:
            print("=" * 60)
            print("NC Item Scope Processor")
            print("=" * 60)

            # Read Excel file
            excel_df = self.read_excel_file()

            # Connect to database
            self.connect()

            # Get table structure
            db_columns = self.get_table_structure()

            # Read existing rows
            db_df = self.read_existing_rows(db_columns)

            # Find missing rows
            missing_rows = self.find_missing_rows(excel_df, db_df)

            # Insert missing rows
            if len(missing_rows) > 0:
                print("\nPreview of rows to be inserted:")
                print(missing_rows.head())

                if auto_confirm:
                    print("\nAuto-confirm enabled. Proceeding with insertion...")
                    self.insert_rows(missing_rows, db_columns)
                else:
                    try:
                        confirm = input("\nProceed with insertion? (yes/no): ").strip().lower()
                        if confirm in ['yes', 'y']:
                            self.insert_rows(missing_rows, db_columns)
                        else:
                            print("Insert operation cancelled by user")
                    except EOFError:
                        print("\nNon-interactive mode detected. Use --yes flag to auto-confirm.")
                        print("Insert operation cancelled.")
            else:
                print("\n✓ All rows from Excel already exist in database")

            print("\n" + "=" * 60)
            print("Processing completed successfully!")
            print("=" * 60)

        except Exception as e:
            print(f"\n✗ Error: {str(e)}", file=sys.stderr)
            sys.exit(1)

        finally:
            self.disconnect()


def main():
    parser = argparse.ArgumentParser(
        description='NC Item Scope Processor - Upload missing rows from Excel to database'
    )
    parser.add_argument(
        '--yes', '-y',
        action='store_true',
        help='Automatically confirm insertion without prompting'
    )

    args = parser.parse_args()

    processor = NCItemScopeProcessor()
    processor.process(auto_confirm=args.yes)


if __name__ == "__main__":
    main()
