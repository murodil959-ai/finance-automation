# Daily Portfolio & Delinquency Report

**Problem:** A daily portfolio and overdue report for a group of microfinance clients took 40–60 minutes of manual work each morning.

**Solution:** Automation (first VBA macro with a "Build report" button, now moving to Python) that builds four daily files from core-banking exports:
- portfolio analysis by region (viloyat) and DPD bucket (1–30 / 31–60 / 61–90 / 90+),
- overdue report with Soft (1–30) and Hard (30+) split,
- 30+ list deduplicated by client, using the worst-bucket rule,
- values-only summary file for management.

Totals are reconciled against the collection department's file.

**Stack:** Excel VBA → Python, Excel
