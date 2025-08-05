# Financial Dashboard

This is a financial dashboard using Python and Excel.  This tool allows users to process CSV files and Excel files for certain data, reformat them into a standardized structure, and append the processed data to an Excel spreadsheet.

## Installation

Go to the release page on GitHub and download the zip folder from the latest version.

## Usage

After downloading the zip folder, there will be an executable called EP_QB_DataConvertUtility.exe.
That executable will be the program that will import and append data to the Excel sheet.
The input folder will hold the input files and log files while the output folder will hold the Excel sheet with all the imported data.

It is important to note that it may take a little bit before the executable is able to run.  That happens because the executable needs to load in all the necessary libraries before starting.

## Options

There are eight options:
1. Import Historical Data
2. Import Balance Data
3. Import Projected Data
4. Import Actual Data
5. Abort Changes
6. Preview Sheets
7. Quit And Open Excel File
8. Quit

The first two options (importing historical and balance data) will import .csv or 
.xlsx files in a specific format. The next two options (importing projected and actual data) 
will import .csv files and format it into one Excel sheet.  Importing any type of data will open a file reader and then preview the contents of the imported data to ensure that the user is importing the correct file.  There are other options, such as the ability to abort changes based on the current session in case a mistake was made in the Excel spreadsheet and previewing the contents of the spreadsheets.

## Important Notes
1. Do NOT delete any of the folders.  Removing any folders will cause the executable to not work.
2. There may be issues with the AntiVirus preventing a user from running this executable.  Please make sure that the AntiVirus allows this program to be run.
3. Importing Excel sheets will only work with Options 1 and 2.