# Corporate_Data_Analyser
This is a simple desktop app I built in Python for turning CSV or Excel files into summary tables and basic charts without opening heavy tools.

How to run it

Install the packages: pip install pandas matplotlib openpyxl

Run the script: python corporate_analyzer.py


What it does

Opens a CSV, XLSX, or XLS file and shows how many rows, columns, and headings are inside.
Separates text columns from number columns automatically (including text columns that mostly contain numbers).
Groups data by one column, runs a calculation (sum, mean, average, max, min, count, or median), sorts highest to lowest, and shows the result in a table.
Saves the summary table as an Excel or CSV file in the same folder as your input file.
Draws bar, column, line, or pie charts inside the window and saves them as PNG images.

Tools used

Python 3
tkinter for the desktop window and tabs
pandas for reading files, grouping, and exporting
matplotlib for charts
openpyxl for writing Excel files


Things to keep in mind

It only groups by one column at a time and does not have date filters or multi-column math.
If a number column starts out as text, previewing a report converts it in place.
Charts show up to 15 rows (or 8 for pie charts) so the labels stay readable.
Exporting uses fixed names based on your input file, so saving again will overwrite the older export in that folder.
