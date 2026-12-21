# Regulatory Report Workbook Updater

Each client keeps a monthly Central Bank report workbook. Updating them meant pasting new source data into input sheets for 9 clients by hand.

**Solution:** a Python script that takes raw exports from `RAW_FOLDER`, fills the input sheets of every client's workbook and saves the updated reports to `HISOBOT` — formulas stay intact.

**Stack:** Python, openpyxl, Excel
