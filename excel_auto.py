     
import configparser
import psycopg2
import openpyxl
import os

# --- 1. Global Configuration Loading (Moved outside of functions for clarity) ---

# Load configuration from config.ini
app_config = configparser.ConfigParser()
app_config.read('config.ini')

# Database Credentials
# Using more descriptive, PEP 8 compliant variable names (lowercase_with_underscores)
db_user_name = app_config['DB_Credentials']['username']
db_pass_word = app_config['DB_Credentials']['password']
db_host_name = app_config['DB_Credentials']['host']
db_port_number = app_config['DB_Credentials']['port']
database_name = app_config['DB_Credentials']['db_name']

# --- 2. Database Connection Management Functions ---

def establish_db_connection():
    """Establishes and returns a connection object to the PostgreSQL database."""
    try:
        connection = psycopg2.connect(
            host=db_host_name,
            port=db_port_number,
            user=db_user_name,
            password=db_pass_word,
            dbname=database_name
        )
        return connection
    except Exception as e:
        print(f"Error establishing database connection: {e}")
        return None

def create_target_table(column_definitions_sql: str):
    """
    Creates the 'DAM_data' table in the database using the provided SQL column definitions.
    The table includes a SERIAL PRIMARY KEY.
    """
    try:
        db_conn = establish_db_connection()
        if db_conn is None:
            return

        db_cursor = db_conn.cursor()
        # The table name is hardcoded as per original functionality
        create_table_sql = f"CREATE TABLE DAM_data (ID SERIAL PRIMARY KEY, {column_definitions_sql})"
        db_cursor.execute(create_table_sql)
        
        print(" Database table 'DAM_data' created successfully.")
        db_conn.commit()
        db_cursor.close()
        db_conn.close()

    except Exception as e:
        # This will often catch the 'table already exists' error, which is fine
        print(f"Error creating table: {e}")

def insert_all_rows(excel_sheet, column_names: list):
    """
    Inserts data from the specified range (rows 6-106, cols 1-8) of the Excel sheet 
    into the 'DAM_data' table.
    """
    try:
        db_conn = establish_db_connection()
        if db_conn is None:
            return

        db_cursor = db_conn.cursor()

        # Format column names for the SQL INSERT statement
        sql_column_names = ", ".join([f'"{c}"' for c in column_names])
        
        # Define the range for data extraction (min_row=6, max_row=106, min_col=1, max_col=8)
        data_rows_iterator = excel_sheet.iter_rows(
            min_row=6, max_row=106, min_col=1, max_col=8, values_only=True
        )

        for row_data in data_rows_iterator:
            # Prepare placeholders for parameterized query (%s for each column)
            placeholders = ", ".join(["%s"] * len(row_data))
            insert_sql = f"INSERT INTO DAM_data ({sql_column_names}) VALUES ({placeholders})"
            
            # Execute the insertion
            db_cursor.execute(insert_sql, row_data)
        
        print(" All data rows inserted into the database.")
        db_conn.commit()
        db_cursor.close()
        db_conn.close()

    except Exception as e:
        print(f"Error inserting data into table: {e}")

# --- 3. Excel Processing Functions ---

def extract_header_info(input_sheet):
    """
    Extracts header values from row 5, columns A to H, cleans them, and prepares 
    both a list of column names and the SQL DDL for table creation.
    """
    # Extract raw header values from the specific cell range 'A5:H5'
    raw_header_values = [cell.value for cell in input_sheet['A5':'H5'][0]]
    print(" Raw header row:", raw_header_values)

    # Clean headers: convert to string, strip spaces, replace internal spaces with underscores
    clean_column_names = [
        str(header_val).strip().replace(" ", "_") 
        for header_val in raw_header_values
    ]
    
    # Prepare SQL column definitions (all columns set to TEXT as per original code)
    sql_column_definitions = ", ".join([f'"{col_name}" TEXT' for col_name in clean_column_names])

    print("🔧 Final SQL column definitions:", sql_column_definitions)
    return clean_column_names, sql_column_definitions

def process_excel_files_in_folder(folder_path):
    """
    Scans the folder for Excel files, loads each one, extracts headers, 
    creates the table, and inserts the data.
    """
    excel_extensions = ('.xls', '.xlsx', '.xlsm', '.xlsb')

    # Find all Excel files
    excel_files_found = [
        file_name for file_name in os.listdir(folder_path)
        if file_name.lower().endswith(excel_extensions)
    ]

    if not excel_files_found:
        return False

    print(" Excel files found:", excel_files_found)

    for file_name in excel_files_found:
        file_full_path = os.path.join(folder_path, file_name)
        print("\n--- Processing File: ---", file_name)

        try:
            # Load the workbook and get the active sheet
            workbook = openpyxl.load_workbook(file_full_path)
            active_sheet = workbook.active

            # 1. Extract headers and SQL structure
            column_names, sql_definitions = extract_header_info(active_sheet)

            # 2. Create the target table
            create_target_table(sql_definitions)

            # 3. Insert all data rows
            insert_all_rows(active_sheet, column_names)

        except Exception as e:
            print(f" Error during file processing of {file_name}: {e}")

    return True

# --- 4. Main Execution Block ---

if __name__ == "__main__":
    # The file path is hardcoded as per original functionality
    input_file_path = r'D:\SSAI\Excel_automation_task-main\Excel_automation_task-main\Excel Automation - Friday Training'
    
    # Execute the core logic
    files_processed = process_excel_files_in_folder(input_file_path)
    
    if not files_processed:
        print("No Excel file found in the specified folder path.")
        exit()

    print("\n\n PROCESS COMPLETED! ")