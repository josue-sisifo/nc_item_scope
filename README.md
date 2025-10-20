# NC Item Scope Processor

Python script to read records from Excel file and upload missing rows to the `nc_item_scope` table in SupplyTigersDB.

## Setup

### 1. Install Python Dependencies

```bash
pip install -r requirements.txt
```

Or using Anaconda:
```bash
conda install pandas pyodbc openpyxl python-dotenv
```

### 2. Configure Database Connection

1. Copy `.env.template` to `.env`:
   ```bash
   copy .env.template .env
   ```

2. Edit `.env` and fill in your database credentials:
   ```
   DB_SERVER=your_sql_server_address
   DB_DATABASE=SupplyTigersDB
   DB_USERNAME=your_username
   DB_PASSWORD=your_password
   DB_DRIVER=ODBC Driver 17 for SQL Server
   ```

### 3. Verify ODBC Driver

Make sure you have SQL Server ODBC driver installed. Common drivers:
- ODBC Driver 17 for SQL Server
- ODBC Driver 18 for SQL Server
- SQL Server Native Client 11.0

To check installed drivers:
```bash
odbcinst -q -d
```

## Usage

Run the processor:

```bash
python nc_item_scope_processor.py
```

## What It Does

1. **Reads Excel File**: Loads all rows from `NC-Item Scope 2.xlsx`
2. **Connects to Database**: Establishes connection to SupplyTigersDB
3. **Reads Existing Data**: Retrieves all current rows from `nc_item_scope` table
4. **Compares Records**: Identifies rows in Excel that don't exist in the database (using all columns for comparison)
5. **Inserts Missing Rows**: Adds the missing rows to the database after user confirmation

## Features

- ✓ Automatic column mapping between Excel and database
- ✓ Batch insertion for better performance
- ✓ User confirmation before inserting data
- ✓ Progress tracking during insertion
- ✓ Error handling and transaction rollback
- ✓ Detailed logging of all operations

## Safety

- The script will show you a preview of rows to be inserted
- You must confirm before any data is written to the database
- All inserts are wrapped in transactions (automatic rollback on error)

## Troubleshooting

### "pyodbc.Error: ('01000', ...)"
- Check your ODBC driver is installed correctly
- Verify the driver name in `.env` matches your installed driver

### "Table 'nc_item_scope' not found"
- Verify the table name in `.env` is correct
- Check you have permissions to access the table

### "No common columns found"
- Ensure Excel column names match database column names
- Check for extra spaces in Excel headers
