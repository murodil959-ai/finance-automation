# Daily Balance Sheet & P&L Report (9 clients)

**Problem:** Every day, balance sheet and P&L had to be assembled by hand from raw ledger exports for 9 microfinance clients. Excel's row limit forced manual deletion of off-balance (9xxxx) and zero-balance accounts.

**Solution:** A Python pipeline that:
- reads raw ledger files dropped into `raw/`,
- takes the report date from the data itself (not the run date),
- filters off-balance and zero accounts automatically,
- adds newly opened income/expense (4xxxx/5xxxx) accounts as rows for every client,
- updates a master file with month-over-month difference columns (adds a new month column automatically),
- archives older files to `history/` and logs each run.

**Stack:** Python, openpyxl/pandas, Excel, Windows Task Scheduler / AI agent trigger
**Result:** a manual daily task turned into a one-click run.
