# Roll Rate (Transition Matrix) Report

Shows how loans move between DPD buckets (0 / 1–30 / 31–60 / 61–90 / 90+ NPL) between two portfolio snapshots.

- Unique loan key: branch + loan ID; overdue days from separate DPD exports
- Snapshot convention: balance is as of the previous business day
- Slicers by region and product, all formulas live in Excel
- Foundation for a collection-staff KPI: +1 point for each improvement, −1 for each worsening

**Stack:** Excel (formulas, slicers), Python for automation
