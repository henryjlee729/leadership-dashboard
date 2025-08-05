import os
import pandas as pd
import echopath_cfo_dashboard as ecd
import tkinter as tk
from tkinter import messagebox
import shutil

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

def import_historical_data(controller, file):
    """
    Imports historical data from .csv files or .xlsx files.  Checks to see if an Excel file is open or if it has already
    been added.
    
    Args:
        controller (GUI stuff): Don't mess with this.
        file: The output file.
    """
    try:
        ecd.insert_data(historical_log_file, file, "Historical Sheet Data", 0)
        controller.show_frame(DashboardPage)
    except PermissionError:
        messagebox.showwarning("Warning", "Error! You must close the Excel file before adding new data!!")
    except TypeError:
        messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")

def import_balance_data(controller, file):
    """
    Imports balance data from .csv files or .xlsx files.  Checks to see if an Excel file is open or if it has already
    been added.
    
    Args:
        controller (GUI stuff): Don't mess with this.
        file: The output file.
    """
    try:
        ecd.insert_data(balance_log_file, file, "Balance Sheet Data", 0)
        controller.show_frame(DashboardPage)
    except PermissionError:
        messagebox.showwarning("Warning", "Error! You must close the Excel file before adding new data!!")
    except TypeError:
        messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")

def import_projected_data(controller, file):
    """
    Imports projected data from .csv files.  Checks to see if an Excel file is open or if it has already
    been added.
    
    Args:
        controller (GUI stuff): Don't mess with this.
        file: The output file.
    """
    try:
        ecd.insert_data(projected_log_file, file, "Financial Sheet Data", 0)
        controller.show_frame(DashboardPage)
    except PermissionError:
        messagebox.showwarning("Warning", "Error! You must close the Excel file before adding new data!!")
    except TypeError:
        messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")

def import_actual_data(controller, file):
    """
    Imports actual data from .csv files.  Checks to see if an Excel file is open or if it has already
    been added.
    
    Args:
        controller (GUI stuff): Don't mess with this.
        file: The output file.
    """
    try:
        projected_data_df = pd.read_excel(excel_file, sheet_name="Financial Sheet Data", usecols="A:C")
        projected_data_df = projected_data_df.dropna(how="all")
        if projected_data_df.empty:
            messagebox.showwarning("Warning", "Error! Yearly projected data is missing!")
        else:
            ecd.insert_data(actual_log_file, file, "Financial Sheet Data", 3)
        controller.show_frame(DashboardPage)
    except PermissionError:
        messagebox.showwarning("Warning", "Error! You must close the Excel file before adding new data!!")
    except TypeError:
        messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")

def abort_changes():
    """
    Aborts changes.
    """
    ecd.restore_previous_session()
    app.quit()

def quit_and_open_excel():
    """
    Quits and opens the Excel file.
    """
    os.system("start ./output/financial_dashboard.xlsx")
    ecd.remove_duplicate_files()
    app.quit()

def remove_duplicate_files():
    """
    Removes duplicate files and then quits the application.
    """
    ecd.remove_duplicate_files()
    app.quit()

def initialize_files():
    """
    Makes the initial files when starting the program.  Makes the output file and log files.
    """
    if not os.path.exists(excel_file):
        df1 = pd.DataFrame(columns=['File Name', 'Date & Time', 'Data Type'])
        df2 = pd.DataFrame(columns=['Account (un-trimmed)', 'Timeframe', 'Amount', 'Account', 'Date Number', 'Date (String)', 'Date (Date Type)'])
        df3 = pd.DataFrame(columns=['Account (un-trimmed)', 'Timeframe', 'Amount', 'Account', 'Date (String)', 'Date (Date Type)'])
        df4 = pd.DataFrame(columns=['Projected Account', 'Projected Timeframe', 'Projected Amount',
                                    'Actual Account', 'Actual Timeframe', 'Actual Amount', 'Difference'])
        with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
            df1.to_excel(writer, index=False, sheet_name="Audit Log")
            df2.to_excel(writer, index=False, sheet_name="Historical Sheet Data")
            df3.to_excel(writer, index=False, sheet_name="Balance Sheet Data")
            df4.to_excel(writer, index=False, sheet_name="Financial Sheet Data")
        shutil.copyfile(excel_file, copy_excel_file)

    if not os.path.exists(excel_file):
        with open(excel_file, "w") as log:
            log.write("")
        shutil.copyfile(excel_file, copy_excel_file)

    if not os.path.exists(historical_log_file):
        with open(historical_log_file, "w") as log:
            log.write("")
        shutil.copyfile(historical_log_file, copy_historical_log_file)

    if not os.path.exists(balance_log_file):
        with open(balance_log_file, "w") as log:
            log.write("")
        shutil.copyfile(balance_log_file, copy_balance_log_file)

    if not os.path.exists(projected_log_file):
        with open(projected_log_file, "w") as log:
            log.write("")
        shutil.copyfile(projected_log_file, copy_projected_log_file)

    if not os.path.exists(actual_log_file):
        with open(actual_log_file, "w") as log:
            log.write("")
        shutil.copyfile(actual_log_file, copy_actual_log_file)

# The foundations of the GUI page
class FinancialDashboard(tk.Tk):
    def __init__(self):
        super().__init__()
        self.container = tk.Frame(self)
        self.container.pack(fill="both", expand=True)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)
        self.protocol("WM_DELETE_WINDOW", remove_duplicate_files)
        self.frames = {}
        for F in (DashboardPage, ImportHistoricalData, ImportBalanceData, ImportProjectedData,
                  ImportActualData, AbortChanges, PreviewSheets):
            frame = F(self.container, self)
            self.frames[F] = frame
            frame.grid(row=0, column=0)
        self.show_frame(DashboardPage)

    def show_frame(self, cont):
        for frame in self.frames.values():
            frame.grid_remove()
        frame = self.frames[cont]
        frame.grid()
        frame.tkraise()
        self.geometry(frame.window_size)
        self.title(frame.window_title)

# The main GUI page
class DashboardPage(tk.Frame):
    window_size = "425x425"
    window_title = "Financial Dashboard Converter"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Welcome! This software organizes financial data \n"
                            "from imported data to an Excel spreadsheet.",
                 font=("Lucida Console", 10)).grid(row=0, column=0, columnspan=2, pady=6)
        buttons = [
            ("Import His Sheet Data", lambda: controller.show_frame(ImportHistoricalData)),
            ("Import Bal Sheet Data", lambda: controller.show_frame(ImportBalanceData)),
            ("Import Projected Data", lambda: controller.show_frame(ImportProjectedData)),
            ("Import Actual Data", lambda: controller.show_frame(ImportActualData)),
            ("Abort Changes", lambda: controller.show_frame(AbortChanges)),
            ("Preview Sheets", lambda: controller.show_frame(PreviewSheets)),
            ("Open Excel Sheet & Quit", quit_and_open_excel),
            ("Quit", remove_duplicate_files),
        ]
        for i, (text, command) in enumerate(buttons):
            row = (i // 2) + 1
            col = (i % 2)
            button = tk.Button(self, text=text, command=command, width=25, height=4, font=("Lucida Console", 10))
            button.grid(row=row, column=col, padx=12, pady=12)
        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)

# Importing historical data GUI page
class ImportHistoricalData(tk.Frame):
    window_size = "430x300"
    window_title = "Import Historical Data"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Select a file to import Historical Data", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Select File",
                  command=lambda: self.open_historical_data(controller),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Back to Dashboard",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

    def open_historical_data(self, controller):
        try:
            file = ecd.get_file()
            if not file:
                return
            if not ecd.is_unique_file(file, historical_log_file):
                messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")
            else:
                content = ""
                timeframes, file_contents = ecd.view_file_contents(historical_log_file, file)
                content += timeframes + "\n"
                content += file_contents + "\n"
                controller.frames[ViewHistoricalFileContents] = ViewHistoricalFileContents(
                    controller.container, controller, content, file)
                controller.frames[ViewHistoricalFileContents] = (
                    ViewHistoricalFileContents(controller.container, controller, content, file))
                controller.frames[ViewHistoricalFileContents].grid(row=0, column=0)
                controller.show_frame(ViewHistoricalFileContents)
        except pd.errors.EmptyDataError:
            messagebox.showwarning("Warning", "Error!  This file is empty!")
        except ValueError:
            messagebox.showwarning("Warning", "Error!  This is not a valid file!!")
        except pd.errors.ParserError:
            messagebox.showwarning("Warning", "Error!  There is an error with parsing!")
        except UnboundLocalError:
            messagebox.showwarning("Warning", "Error!  This is not a valid CSV or Excel file!")

# Viewing imported historical data GUI page
class ViewHistoricalFileContents(tk.Frame):
    window_size = "1225x625"
    window_title = "View File Contents"
    def __init__(self, parent, controller, content, file):
        super().__init__(parent)
        tk.Label(self, text="File Contents", font=("Lucida Console", 10)).pack(pady=10)
        text_box = tk.Text(self, font=("Lucida Console", 9), height=25, width=280, wrap="word")
        text_box.pack(pady=5, padx=10)
        text_box.insert("1.0", content)
        text_box.config(state="disabled")
        tk.Label(self, text="Do you want to import this file?", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Yes, Import Data",
                  command=lambda: import_historical_data(controller, file),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="No, Select Another File",
                  command=lambda: controller.show_frame(ImportHistoricalData),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Cancel",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

# Importing balance data GUI page
class ImportBalanceData(tk.Frame):
    window_size = "430x300"
    window_title = "Import Balance Data"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Select a file to import Balance Data", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Select File",
                  command=lambda: self.open_balance_data(controller),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Back to Dashboard",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

    def open_balance_data(self, controller):
        try:
            file = ecd.get_file()
            if not file:
                return
            if not ecd.is_unique_file(file, balance_log_file):
                messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")
            else:
                content = ""
                timeframes, file_contents = ecd.view_file_contents(balance_log_file, file)
                content += timeframes + "\n"
                content += file_contents + "\n"
                controller.frames[ViewBalanceFileContents] = ViewBalanceFileContents(
                    controller.container, controller, content, file)
                controller.frames[ViewBalanceFileContents] = (
                    ViewBalanceFileContents(controller.container, controller, content, file))
                controller.frames[ViewBalanceFileContents].grid(row=0, column=0)
                controller.show_frame(ViewBalanceFileContents)
        except pd.errors.EmptyDataError:
            messagebox.showwarning("Warning", "Error!  This file is empty!")
        except ValueError:
            messagebox.showwarning("Warning", "Error!  This is not a valid file!!")
        except pd.errors.ParserError:
            messagebox.showwarning("Warning", "Error!  There is an error with parsing!")
        except UnboundLocalError:
            messagebox.showwarning("Warning", "Error!  This is not a valid CSV or Excel file!")

# Viewing imported balance data GUI page
class ViewBalanceFileContents(tk.Frame):
    window_size = "1150x625"
    window_title = "View File Contents"
    def __init__(self, parent, controller, content, file):
        super().__init__(parent)
        tk.Label(self, text="File Contents", font=("Lucida Console", 10)).pack(pady=10)
        text_box = tk.Text(self, font=("Lucida Console", 9), height=25, width=260, wrap="word")
        text_box.pack(pady=5, padx=10)
        text_box.insert("1.0", content)
        text_box.config(state="disabled")
        tk.Label(self, text="Do you want to import this file?", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Yes, Import Data",
                  command=lambda: import_balance_data(controller, file),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="No, Select Another File",
                  command=lambda: controller.show_frame(ImportBalanceData),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Cancel",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

# Importing projected data GUI page
class ImportProjectedData(tk.Frame):
    window_size = "430x300"
    window_title = "Import Projected Data"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Select a file to import Projected Data", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Select File",
                  command=lambda: self.open_projected_data(controller),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Back to Dashboard",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

    def open_projected_data(self, controller):
        try:
            file = ecd.get_file()
            if not file:
                return
            if not ecd.is_unique_file(file, projected_log_file):
                messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")
            else:
                content = ""
                timeframes, file_contents = ecd.view_file_contents(projected_log_file, file)
                content += timeframes + "\n"
                content += file_contents + "\n"
                controller.frames[ViewProjectedFileContents] = ViewProjectedFileContents(
                    controller.container, controller, content, file)
                controller.frames[ViewProjectedFileContents] = (
                    ViewProjectedFileContents(controller.container, controller, content, file))
                controller.frames[ViewProjectedFileContents].grid(row=0, column=0)
                controller.show_frame(ViewProjectedFileContents)
        except pd.errors.EmptyDataError:
            messagebox.showwarning("Warning", "Error!  This file is empty!")
        except ValueError:
            messagebox.showwarning("Warning", "Error!  This is not a valid file!!")
        except pd.errors.ParserError:
            messagebox.showwarning("Warning", "Error!  There is an error with parsing!")
        except UnboundLocalError:
            messagebox.showwarning("Warning", "Error!  This is not a valid CSV or Excel file!")

# Viewing imported projected data GUI page
class ViewProjectedFileContents(tk.Frame):
    window_size = "1150x625"
    window_title = "View File Contents"
    def __init__(self, parent, controller, content, file):
        super().__init__(parent)
        tk.Label(self, text="File Contents", font=("Lucida Console", 10)).pack(pady=10)
        text_box = tk.Text(self, font=("Lucida Console", 9), height=25, width=260, wrap="word")
        text_box.pack(pady=5, padx=10)
        text_box.insert("1.0", content)
        text_box.config(state="disabled")
        tk.Label(self, text="Do you want to import this file?", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Yes, Import Data",
                  command=lambda: import_projected_data(controller, file),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="No, Select Another File",
                  command=lambda: controller.show_frame(ImportProjectedData),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Cancel",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

# Importing actual data GUI page
class ImportActualData(tk.Frame):
    window_size = "430x300"
    window_title = "Import Actual Data"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Select a file to import Actual Data", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Select File",
                  command=lambda: self.open_actual_data(controller),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Back to Dashboard",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

    def open_actual_data(self, controller):
        try:
            projected_data_df = pd.read_excel(excel_file, sheet_name="Financial Sheet Data", usecols="A:C")
            projected_data_df = projected_data_df.dropna(how="all")
            if projected_data_df.empty:
                messagebox.showwarning("Warning", "Error! Yearly projected data is missing!")
            else:
                file = ecd.get_file()
                if not file:
                    return
                if not ecd.is_unique_file(file, actual_log_file):
                    messagebox.showwarning("Warning", "Error!  You already added this file or this file has duplicate data!")
                else:
                    content = ""
                    timeframes, file_contents = ecd.view_file_contents(actual_log_file, file)
                    content += timeframes + "\n"
                    content += file_contents + "\n"
                    controller.frames[ViewActualFileContents] = ViewActualFileContents(
                        controller.container, controller, content, file)
                    controller.frames[ViewActualFileContents] = (
                        ViewActualFileContents(controller.container, controller, content, file))
                    controller.frames[ViewActualFileContents].grid(row=0, column=0)
                    controller.show_frame(ViewActualFileContents)
        except pd.errors.EmptyDataError:
            messagebox.showwarning("Warning", "Error!  This file is empty!")
        except ValueError:
            messagebox.showwarning("Warning", "Error!  This is not a valid file!!")
        except pd.errors.ParserError:
            messagebox.showwarning("Warning", "Error!  There is an error with parsing!")
        except UnboundLocalError:
            messagebox.showwarning("Warning", "Error!  This is not a valid CSV or Excel file!")

# Viewing imported actual data GUI page
class ViewActualFileContents(tk.Frame):
    window_size = "1150x625"
    window_title = "View File Contents"
    def __init__(self, parent, controller, content, file):
        super().__init__(parent)
        tk.Label(self, text="File Contents", font=("Lucida Console", 10)).pack(pady=10)
        text_box = tk.Text(self, font=("Lucida Console", 9), height=25, width=260, wrap="word")
        text_box.pack(pady=5, padx=10)
        text_box.insert("1.0", content)
        text_box.config(state="disabled")
        tk.Label(self, text="Do you want to import this file?", font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Yes, Import Data",
                  command=lambda: import_actual_data(controller, file),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="No, Select Another File",
                  command=lambda: controller.show_frame(ImportActualData),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Cancel",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

# Aborting changes GUI page
class AbortChanges(tk.Frame):
    window_size = "430x400"
    window_title = "Abort Changes"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Are you sure you want to abort these changes? \n" +
                            "If you say yes, then all of the changes from this \n" +
                            "session will be lost and the program will quit!",
                 font=("Lucida Console", 10)).pack(pady=10)
        tk.Button(self, text="Yes, Abort Changes!",
                  command=abort_changes,
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="No, Go Back.",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

# Preview Excel sheets GUI page
class PreviewSheets(tk.Frame):
    window_size = "430x400"
    window_title = "Preview Sheets"
    def __init__(self, parent, controller):
        super().__init__(parent)
        tk.Label(self, text="Which sheet would you like to preview?",
                 font=("Lucida Console", 10)).pack(pady=10)
        options = ["Historical Sheet Data", "Balance Sheet Data", "Financial Sheet Data", "Audit Log"]
        self.clicked = tk.StringVar()
        self.clicked.set(options[0])
        dropdown = tk.OptionMenu(self, self.clicked, *options)
        dropdown.config(font=("Lucida Console", 10))
        dropdown.pack(pady=10, ipadx=15, ipady=10)
        tk.Button(self, text="Preview Selected Sheet",
                  command=lambda: self.preview_selected_sheet(controller),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Back to Dashboard",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

    def preview_selected_sheet(self, controller):
        sheet_name = self.clicked.get()
        content = ecd.iterate_through_sheet(sheet_name)
        controller.frames[ViewSheetContents] = ViewSheetContents(controller.container, controller, content)
        controller.frames[ViewSheetContents].grid(row=0, column=0)
        controller.show_frame(ViewSheetContents)

# View contents of an Excel sheet GUI page
class ViewSheetContents(tk.Frame):
    window_size = "1375x625"
    window_title = "View Sheet Contents"
    def __init__(self, parent, controller, content):
        super().__init__(parent)
        tk.Label(self, text="Sheet Data", font=("Lucida Console", 10)).pack(pady=10)
        frame = tk.Frame(self)
        frame.pack(pady=5, padx=10, fill="both", expand=True)
        scrollbar = tk.Scrollbar(frame)
        scrollbar.pack(side="right", fill="y")
        text_box = tk.Text(frame, font=("Lucida Console", 10), height=25, width=200, wrap="word", yscrollcommand=scrollbar.set)
        text_box.pack(side="left", fill="both", expand=True)
        text_box.insert("1.0", content)
        text_box.config(state="disabled")
        scrollbar.config(command=text_box.yview)
        tk.Button(self, text="Back to Preview Sheets",
                  command=lambda: controller.show_frame(PreviewSheets),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)
        tk.Button(self, text="Back to Dashboard",
                  command=lambda: controller.show_frame(DashboardPage),
                  width=25, height=4, font=("Lucida Console", 10)).pack(pady=5)

if __name__ == "__main__":
    initialize_files()
    ecd.make_duplicate_files()
    app = FinancialDashboard()
    app.mainloop()
