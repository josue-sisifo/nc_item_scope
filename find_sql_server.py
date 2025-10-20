"""
Helper script to find the correct SQL Server instance
"""

import pyodbc
import sys

# Set UTF-8 encoding for Windows console
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

# Common SQL Server instance names to try
server_names = [
    'localhost',
    'localhost\\SQLEXPRESS',
    'localhost\\MSSQLSERVER',
    '.\\SQLEXPRESS',
    '(local)',
    '(localdb)\\MSSQLLocalDB',
    'localhost\\SQL2019',
    'localhost\\SQL2022',
]

drivers = [
    'ODBC Driver 17 for SQL Server',
    'ODBC Driver 18 for SQL Server',
    'SQL Server Native Client 11.0',
    'SQL Server',
]

print("Testing SQL Server connections...")
print("=" * 60)

username = "sisifodba"
password = "123ABCde@"
database = "SupplyTigersDB"

found_connections = []

for driver in drivers:
    try:
        # Check if driver exists
        available_drivers = [x for x in pyodbc.drivers() if driver in x]
        if not available_drivers:
            continue

        actual_driver = available_drivers[0]
        print(f"\nTrying driver: {actual_driver}")

        for server in server_names:
            try:
                connection_string = (
                    f"DRIVER={{{actual_driver}}};"
                    f"SERVER={server};"
                    f"DATABASE={database};"
                    f"UID={username};"
                    f"PWD={password};"
                    "Connection Timeout=3;"
                )

                print(f"  Testing {server}...", end=" ")
                conn = pyodbc.connect(connection_string)
                conn.close()

                print("✓ SUCCESS!")
                found_connections.append({
                    'server': server,
                    'driver': actual_driver,
                    'database': database
                })

            except pyodbc.Error as e:
                error_msg = str(e).split('\n')[0][:80]
                print(f"✗ Failed: {error_msg}")

    except Exception as e:
        continue

print("\n" + "=" * 60)
if found_connections:
    print("\n✓ Found working connection(s):")
    for conn in found_connections:
        print(f"\n  Server: {conn['server']}")
        print(f"  Driver: {conn['driver']}")
        print(f"  Database: {conn['database']}")
        print("\n  Update your .env file with:")
        print(f"  DB_SERVER={conn['server']}")
        print(f"  DB_DRIVER={conn['driver']}")
else:
    print("\n✗ No working connections found.")
    print("\nAvailable ODBC drivers on your system:")
    for driver in pyodbc.drivers():
        print(f"  - {driver}")
    print("\nPlease check:")
    print("  1. SQL Server is installed and running")
    print("  2. The database name 'SupplyTigersDB' is correct")
    print("  3. Your username and password are correct")
    print("  4. SQL Server is configured to accept SQL Server authentication")
