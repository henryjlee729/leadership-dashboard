import pandas as pd
import os
import calendar
import openpyxl
import datetime
import tkinter as tk
import hashlib
import shutil
from tabulate import tabulate
from tkinter import filedialog
from openpyxl.utils import get_column_letter

# All files utilized in the program
historical_log_file = os.path.join(os.getcwd(), "input_folder", "historical_log_file.txt")
copy_historical_log_file = os.path.join(os.getcwd(), "input_folder", "historical_log_file_copy.txt")
balance_log_file = os.path.join(os.getcwd(), "input_folder", "balance_log_file.txt")
copy_balance_log_file = os.path.join(os.getcwd(), "input_folder", "balance_log_file_copy.txt")
projected_log_file = os.path.join(os.getcwd(), "input_folder", "projected_log_file.txt")
copy_projected_log_file = os.path.join(os.getcwd(), "input_folder", "projected_log_file_copy.txt")
actual_log_file = os.path.join(os.getcwd(), "input_folder", "actual_log_file.txt")
copy_actual_log_file = os.path.join(os.getcwd(), "input_folder", "actual_log_file_copy.txt")
excel_file = os.path.join(os.getcwd(), "output", "financial_dashboard.xlsx")
copy_excel_file = os.path.join(os.getcwd(), "output", "financial_dashboard_copy.xlsx")
last_saved_dir = os.path.join(os.getcwd(), "input_folder")

def get_file():
    """
    Opens up a file opener UI. Returns a file path if the file path exists.  
    Otherwise, it returns None.
    """
    root = tk.Tk()
    root.withdraw()
    global last_saved_dir
    file_path = filedialog.askopenfilename(initialdir=last_saved_dir)
    if file_path:
        last_saved_dir = filedialog.os.path.dirname(file_path)
        return file_path
    else:
        return None

def calculate_checksum(file_path):
    """
    Calculates the checksum of a file by usng hashlib and a chunk size of 8192.
    Returns the checksum of a file.

    Args:
        file_path (string): File path to a data file.
    """
    with open(file_path, 'rb') as file:
        m = hashlib.md5()
        while True:
            chunk = file.read(8192)
            if not chunk:
                break
            m.update(chunk)
    return m.hexdigest()

def is_unique_file(file_path, log_file):
    """
    Checks to see if a file is unique or not.  Opens up a specific log file and checks 
    a file's checksum value.  Returns false if the file's checksum value is detected. 
    Otherwise, it returns true.

    Args:
        file_path (string): A file path to the file data.
        log_file (string): A file path to the log file.
    """
    file_checksum = calculate_checksum(file_path)
    with open(log_file, "r") as log:
        for line in log:
            logged_file, logged_checksum = line.strip().split(",")
            if logged_checksum == file_checksum:
                return False
    return True

def write_to_log_file(log_file, file_path):
    """
    Writes the checksum to a log file.

    Args:
        file_path (string): A file path to the file data.
        log_file (string): A file path to the log file.
    """
    file_checksum = calculate_checksum(file_path)
    with open(log_file, "a") as log:
        log.write(f"{file_path},{file_checksum}\n")

def construct_df_from_csv(csv_file):
    """
    Transfers a CSV file to a formatted pandas dataframe.  Renames the columns of the dataframe
    while also removing the 'TOTAL' column.  Returns the dataframe made from the CSV file and the
    time columns in the dataframe.

    Args:
        csv_file (string): A file path to a CSV file.
    """
    data = pd.read_csv(csv_file, na_filter=False, encoding='ISO-8859-1')
    df = pd.DataFrame(data)
    df = df.rename(columns={'Unnamed: 0': 'Income/Expense'})
    if df.columns[-1] == 'TOTAL':
        time_columns = df.columns[1:-1]
    else:
        time_columns = df.columns[1:]
    return df, time_columns

def get_timeframe(column):
    """
    Returns the timeframe for historical and balance sheets.  Takes the column 
    and transforms it into a month and year string as well as its date number.
    Returns the month and year string for historical and balance sheets as well as
    a data number for the historical and balance sheets.

    Args:
        column (string): A column from a data file.
    """
    month_number_pair = {
        "Jan": "01",
        "Feb": "02",
        "Mar": "03",
        "Apr": "04",
        "May": "05",
        "Jun": "06",
        "Jul": "07",
        "Aug": "08",
        "Sep": "09",
        "Oct": "10",
        "Nov": "11",
        "Dec": "12"
    }
    for key, value in month_number_pair.items():
        if len(column) <= 6 and column[0:3] == key:
            temp_time = column
            month_number = value
            date_number = "20" + column[-2:] + month_number
        elif len(column) > 6 and column[0:3] == key:
            month_number = value
            date_number = "20" + column[-2:] + month_number
            temp_time = column[0:3] + " " + column[-2:]
        elif column[-3:] == key:
            month_number = value
            date_number = "20" + column[0:2] + month_number
            temp_time = column[-3:] + " " + column[0:2]
        elif len(column) > 6 and column[6] == ",":
            month_number = value
            date_number = "20" + column[-2:] + month_number
            temp_time = column[0:3] + " " + column[-2:]
    return temp_time, date_number

def remove_trailing_zeros(val):
    """
    Checks to see if the value is a float value.  If it does, it removes the trailing zeroes.
    
    Args:
        val (string/float): A string/float value
    """
    if isinstance(val, float):  # Check if it's a float
        return str(val).rstrip('0').rstrip('.') if '.' in str(val) else str(val)
    return val

def format_csv_columns_data(csv_file):
    """
    Read a CSV file and reformats the data to seven columns.  Returns a reformatted dataframe
    from the CSV file as well as the time columns describing the time period of the CSV file.
    
    Args:
        csv_file (string): A file path to a CSV file.
    """
    df1, time_columns = construct_df_from_csv(csv_file)
    data_frames = []
    for time_column in time_columns:
        for i in range(len(df1)):
            temp_time, date_number = get_timeframe(time_column)
            month_year = datetime.datetime.strptime(temp_time, "%b %y")
            year = month_year.year
            month = month_year.month
            last_day = calendar.monthrange(year, month)[1]
            if df1.loc[i, time_column] == '':
                new_data = {
                    'Account (un-trimmed)': df1.iloc[i, 0],  # exact as the account but may be different in the future
                    'Timeframe': temp_time,
                    'Amount': '',
                    'Account': df1.iloc[i, 0],
                    'Date Number': float(date_number),
                    'Date (String)': temp_time,
                    'Date (Object)': datetime.datetime(year, month, last_day, 23, 59, 59),
                }
            else:
                new_data = {
                    'Account (un-trimmed)': df1.iloc[i, 0],  # exact as the account but may be different in the future
                    'Timeframe': temp_time,
                    'Amount': float(df1.loc[i, time_column]),
                    'Account': df1.iloc[i, 0],
                    'Date Number': float(date_number),
                    'Date (String)': temp_time,
                    'Date (Object)': datetime.datetime(year, month, last_day, 23, 59, 59),
                }
            new_rows_df = pd.DataFrame([new_data])
            data_frames.append(new_rows_df)
    df2 = pd.concat(data_frames, ignore_index=True)
    df2 = df2.dropna(how="all")
    return df2, time_columns

def format_excel_columns_data(xlsx_file):
    """
    Read an Excel file and reformats the data to seven columns.  Returns a reformatted dataframe
    from the Excel file as well as the time columns describing the time period of the Excel file.
    
    Args:
        xlsx_file (string): A file path to an Excel file.
    """
    df1 = pd.read_excel(xlsx_file, na_filter=False)
    account_column_df = pd.DataFrame(df1, columns=['Unnamed: 0', 'Unnamed: 1', 'Unnamed: 2',
                                                  'Unnamed: 3', 'Unnamed: 4', 'Unnamed: 5'])
    account_df = []
    for column in account_column_df:
        obj = account_column_df[column]
        for item in obj.values:
            if item != '':
                account_df.append(item)

    excel_file_df = pd.read_excel(xlsx_file, na_filter=False)
    cols = []
    i = 1
    for column in excel_file_df.columns:
        if "Unnamed" not in column and "TOTAL" not in column:
            cols.append(get_column_letter(i))
        i += 1
    df2 = pd.read_excel(xlsx_file, na_filter=False,  usecols=','.join(cols))

    data_frames = []
    for column in df2:
        count = 0
        for item in df2[column].values:
            temp_time, date_number = get_timeframe(column)
            month_year = datetime.datetime.strptime(temp_time, "%b %y")
            year = month_year.year
            month = month_year.month
            last_day = calendar.monthrange(year, month)[1]
            if item == '':
                new_data = {
                    'Account (un-trimmed)': account_df[count],
                    'Timeframe': temp_time,
                    'Amount': '',
                    'Account ': account_df[count],
                    'Date Number': float(date_number),
                    'Date (String)': temp_time,
                    'Date (Object)': datetime.datetime(year, month, last_day, 23, 59, 59),
                }
            else:
                new_data = {
                    'Account (un-trimmed)': account_df[count],
                    'Timeframe': temp_time,
                    'Amount': float(item),
                    'Account ': account_df[count],
                    'Date Number': float(date_number),
                    'Date (String)': temp_time,
                    'Date (Object)': datetime.datetime(year, month, last_day, 23, 59, 59),
                }
            new_rows_df = pd.DataFrame([new_data])
            data_frames.append(new_rows_df)
            count += 1
    df3 = pd.concat(data_frames, ignore_index=True)
    df3 = df3.dropna(how="all")
    return df3, df2.columns

def format_projected_data(csv_file):
    """
    Reads a projected data file and reformats it to three columns.  Returns a reformatted dataframe
    from the CSV file as well as the time columns describing the time period of the CSV file.
    
    Args:
        csv_file (string): A file path to an CSV file.
    """
    df1, time_columns = construct_df_from_csv(csv_file)
    data_frames = []
    for time_column in time_columns:
        for i in range(len(df1)):
            temp_time = time_column
            if time_column[2] == "-":
                temp_time = time_column[-3:] + " " + time_column[0:2]
            if df1.loc[i, time_column] == '':
                new_data = {
                    'Account': df1.iloc[i, 0],
                    'Timeframe': temp_time,
                    'Projected Amount': '',
                }
            else:
                new_data = {
                    'Account': df1.iloc[i, 0],
                    'Timeframe': temp_time,
                    'Projected Amount': float(df1.loc[i, time_column]),
                }
            new_rows_df = pd.DataFrame([new_data])
            data_frames.append(new_rows_df)
    df2 = pd.concat(data_frames, ignore_index=True)
    df2 = df2.dropna(how="all")
    return df2, time_columns

def format_actual_data(csv_file):
    """
    Reads an actual data file and reformats it to four columns.  Returns a reformatted dataframe
    from the CSV file as well as the time columns describing the time period of the CSV file.
    
    Args:
        csv_file (string): A file path to an CSV file.
    """
    df1, time_columns = construct_df_from_csv(csv_file)
    excel_df = pd.read_excel(excel_file, sheet_name="Financial Sheet Data", usecols="A:C")
    time = time_columns[0]
    time = time[-3:] + " " + time[0:2]
    filtered_df = excel_df[excel_df['Timeframe'] == time]
    filtered_df = filtered_df["Projected Amount"].astype(float)
    filtered_df.reset_index(drop=True, inplace=True)
    data_frames = []
    for time_column in time_columns:
        for i in range(len(df1)):
            temp_time = time_column
            if time_column[2] == "-":
                temp_time = time_column[-3:] + " " + time_column[0:2]
            if df1.loc[i, time_column] == '':
                new_data = {
                    'Account': df1.iloc[i, 0],
                    'Timeframe': temp_time,
                    'Actual Amount': '',
                }
            else:
                new_data = {
                    'Account': df1.iloc[i, 0],
                    'Timeframe': temp_time,
                    'Actual Amount': float(df1.loc[i, time_column]),
                }
            new_rows_df = pd.DataFrame([new_data])
            data_frames.append(new_rows_df)
    df2 = pd.concat(data_frames, ignore_index=True)
    df3 = df2.assign(Difference = df2['Actual Amount'] - filtered_df)
    df3.fillna('', inplace=True)
    return df3, time_columns

# Adds an entry to the audit log
def audit_file_entry(file, sheet_location):
    """
    Reads a specific data file and adds an entry to the audit log.  Returns a reformatted dataframe
    from the data file as well as the time columns describing the time period of data CSV file.
    
    Args:
        file (string): A file path to a data file.
        sheet_location (string): The selected sheet in the output file.
    """
    if sheet_location == 1:
        data_type = "Historical Sheet Data"
    elif sheet_location == 2:
        data_type = "Balance Sheet Data"
    elif sheet_location == 3:
        data_type = "Financial Sheet Data (projected)"
    else:
        data_type = "Financial Sheet Data (actual)"
    new_data = {
        'File Name': file,
        'Date & Time': datetime.datetime.now(),
        'Data Type': data_type,
    }
    new_row_df = pd.DataFrame([new_data])
    return new_row_df

def create_audit_log(file, sheet_location):
    """
    Creates the audit log in the output file.
    
    Args:
        file (string): A file path to the output file.
        sheet_location (string): The selected sheet in the output file.
    """
    audit_df = audit_file_entry(file, sheet_location)
    append_audit_data(audit_df, excel_file, "Audit Log", 0)

def append_column_data(df, file, sheet_name, start_col):
    """
    Appends historical and balance data from a dataframe to their respective sheets.
    
    Args:
        df (dataframe): A dataframe to add to the output file.
        file (string): The file path to the output file.
        sheet_name (string): The selected sheet in the output file.
        start_col (int): The starting column in a specific sheet name.
    """
    with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists="overlay") as writer:
        workbook = writer.book
        worksheet = workbook[sheet_name]
        start_row = worksheet.max_row
        df.to_excel(writer, index=False, header=False, startrow=start_row, startcol=start_col,
                    sheet_name=sheet_name)

def append_projected_data(df, file, sheet_name, start_col):
    """
    Appends yearly projected from a dataframe to the financial sheet.
    
    Args:
        df (dataframe): A dataframe to add to the output file.
        file (string): The file path to the output file.
        sheet_name (string): The selected sheet in the output file.
        start_col (int): The starting column in a specific sheet name.
    """
    projected_data_df = pd.read_excel(file, sheet_name=sheet_name, usecols="A:C")
    projected_data_df = projected_data_df.dropna(how="all")
    number_of_rows = projected_data_df.shape[0]
    with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists="overlay") as writer:
        start_row = number_of_rows
        df.to_excel(writer, index=False, header=(number_of_rows == 0), startrow=start_row, startcol=start_col,
                    sheet_name=sheet_name)

def append_actual_data(df, file, sheet_name, start_col):
    """
    Appends actual data from a dataframe to the financial sheet.
    
    Args:
        df (dataframe): A dataframe to add to the output file.
        file (string): The file path to the output file.
        sheet_name (string): The selected sheet in the output file.
        start_col (int): The starting column in a specific sheet name.
    """
    actual_data_df = pd.read_excel(file, sheet_name=sheet_name, usecols="D:F")
    actual_data_df = actual_data_df.dropna(how="all")
    number_of_rows = actual_data_df.shape[0]
    if number_of_rows != 0:
        number_of_rows += 1
    with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists="overlay") as writer:
        start_row = number_of_rows
        df.to_excel(writer, index=False, header=(number_of_rows == 0), startrow=start_row, startcol=start_col,
                    sheet_name=sheet_name)

def append_audit_data(df, file, sheet_name, start_col):
    """
    Appends audit data from a dataframe to the audit sheet.
    
    Args:
        df (dataframe): A dataframe to add to the output file.
        file (string): The file path to the output file.
        sheet_name (string): The selected sheet in the output file.
        start_col (int): The starting column in a specific sheet name.
    """
    with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists="overlay") as writer:
        workbook = writer.book
        worksheet = workbook[sheet_name]
        start_row = worksheet.max_row
        df.to_excel(writer, index=False, header=False, startrow=start_row, startcol=start_col,
                    sheet_name=sheet_name)

def iterate_through_sheet(sheet_name):
    """
    Iterates through a specified sheet (useful for debugging).  Returns the contents of an Excel sheet.
    
    Args:
        sheet_name (string): The name of the specific Excel sheet.
    """
    content = []
    wb = openpyxl.load_workbook(excel_file)
    sheet = wb[sheet_name]
    for row in sheet.iter_rows(values_only=True):
        content.append(row)
    content = tabulate(content, tablefmt='psql')
    return content

def insert_data(log_file, file, sheet_name, start_col):
    """
    Checks the log file to see which data sheet to add to and then appends data into the Excel sheet.
    
    Args:
        log_file (dataframe): The file path to a specific log file.
        file (string): The file path of the data file.
        sheet_name (string): The selected sheet in the output file.
        start_col (int): The starting column in a specific sheet name.
    """
    if log_file == historical_log_file: # check a string split
        if file[-3:] == "csv" or file[-3:] == "CSV":
            df, time_columns = format_csv_columns_data(file)
        elif file[-4:] == "xlsx" or file[-4:] == "XLSX":
            df, time_columns = format_excel_columns_data(file)
        append_column_data(df, excel_file, sheet_name, start_col)
        create_audit_log(file, 1)
        write_to_log_file(historical_log_file, file)

    elif log_file == balance_log_file:
        if file[-3:] == "csv" or file[-3:] == "CSV":
            df, time_columns = format_csv_columns_data(file)
        elif file[-4:] == "xlsx" or file[-4:] == "XLSX":
            df, time_columns = format_excel_columns_data(file)
        append_column_data(df, excel_file, sheet_name, start_col)
        create_audit_log(file, 2)
        write_to_log_file(balance_log_file, file)

    elif log_file == projected_log_file:
        df, time_columns = format_projected_data(file)
        append_projected_data(df, excel_file, sheet_name, start_col)
        create_audit_log(file, 3)
        write_to_log_file(projected_log_file, file)

    elif log_file == actual_log_file:
        df, time_columns = format_actual_data(file)
        append_actual_data(df, excel_file, sheet_name, start_col)
        create_audit_log(file, 4)
        write_to_log_file(actual_log_file, file)

def view_file_contents(log_file, file):
    """
    Adds data to a specific sheet for both CSV and Excel files.  Returns the start and end times
    of a datafile as well as the first and five last lines of a data file.
    
    Args:
        log_file (dataframe): The file path to a specific log file.
        file (string): The file path of the data file.
    """
    if log_file == historical_log_file:
        if file[-3:] == "csv" or file[-3:] == "CSV":
            df, time_columns = format_csv_columns_data(file)
        elif file[-4:] == "xlsx" or file[-4:] == "XLSX":
            df, time_columns = format_excel_columns_data(file)
        return display_timeframe(time_columns), confirm_file(df)
    elif log_file == balance_log_file:
        if file[-3:] == "csv" or file[-3:] == "CSV":
            df, time_columns = format_csv_columns_data(file)
        elif file[-4:] == "xlsx" or file[-4:] == "XLSX":
            df, time_columns = format_excel_columns_data(file)
        return display_timeframe(time_columns), confirm_file(df)
    elif log_file == projected_log_file:
        df, time_columns = format_projected_data(file)
        return display_timeframe(time_columns), confirm_file(df)
    elif log_file == actual_log_file:
        df, time_columns = format_actual_data(file)
        return display_timeframe(time_columns), confirm_file(df)

def display_timeframe(time_columns):
    """
    Displays the timeframe for a specific dataframe.  Returns a string describing the span of a dataframe.
    
    Args:
        time_columns (array): The time columns describing the time period of the CSV file.
    """
    formatted_time = []
    time = time_columns[0]
    if time[2] == '-' and len(time) <= 6:
        for time_column in time_columns:
            formatted_time.append(time_column[-3:] + " " + time_column[0:2])
    elif time[3] == ' ' and len(time) > 6:
        for time_column in time_columns:
            formatted_time.append(time_column[0:3] + " " + time_column[-2:])
    else:
        formatted_time = time_columns
    if len(formatted_time) == 1:
        return f"This file covers {formatted_time[0]}."
    else:
        return f"This file covers from {formatted_time[0]} to {formatted_time[-1]}."

def confirm_file(df):
    """
    Basic functionality to confirm if a user wants to add a specific data file.  Returns a string
    that describes the first and last five lines of a data file.
    
    Args:
        df (dataframe): A dataframe made from a specific data file.
    """
    df = df.apply(lambda col: col.apply(remove_trailing_zeros) if col.dtype == 'float64' else col)
    content = ""
    content += "This is the contents of the file you wish to add.\n"
    content += "First Five Lines:\n"
    content += tabulate(df.head(5), headers='keys', tablefmt='psql')
    content += "\n"
    content += "Last Five Lines:\n"
    content += tabulate(df.tail(5), headers='keys', tablefmt='psql')
    return content

def make_duplicate_files():
    """
    Makes the duplicate files when starting the program.
    """
    if os.path.exists(excel_file):
        shutil.copyfile(excel_file, copy_excel_file)
    if os.path.exists(historical_log_file):
        shutil.copyfile(historical_log_file, copy_historical_log_file)
    if os.path.exists(balance_log_file):
        shutil.copyfile(balance_log_file, copy_balance_log_file)
    if os.path.exists(projected_log_file):
        shutil.copyfile(projected_log_file, copy_projected_log_file)
    if os.path.exists(actual_log_file):
        shutil.copyfile(actual_log_file, copy_actual_log_file)

def remove_duplicate_files():
    """
     Removes the duplicate copy files when exiting the program.
    """
    if os.path.isfile(copy_excel_file):
        os.remove(copy_excel_file)
    if os.path.isfile(copy_historical_log_file):
        os.remove(copy_historical_log_file)
    if os.path.isfile(copy_balance_log_file):
        os.remove(copy_balance_log_file)
    if os.path.isfile(copy_projected_log_file):
        os.remove(copy_projected_log_file)
    if os.path.isfile(copy_actual_log_file):
        os.remove(copy_actual_log_file)

def restore_previous_session():
    """
    Removes the current file and renames the old copy.
    """
    os.remove(excel_file)
    os.rename(copy_excel_file, excel_file)
    if os.path.isfile(historical_log_file):
        os.remove(historical_log_file)
        os.rename(copy_historical_log_file, historical_log_file)
    if os.path.isfile(balance_log_file):
        os.remove(balance_log_file)
        os.rename(copy_balance_log_file, balance_log_file)
    if os.path.isfile(projected_log_file):
        os.remove(projected_log_file)
        os.rename(copy_projected_log_file, projected_log_file)
    if os.path.isfile(actual_log_file):
        os.remove(actual_log_file)
        os.rename(copy_actual_log_file, actual_log_file)