# Court / Notary / Enforcement (MIB) Report

Recurring report on overdue loans passed to court, to notaries and to the enforcement bureau (MIB).

- Splits cases into court vs notary writs; separates small postal-cost cases and state-fee cases
- Finds duplicates (same client + same organization) and keeps the largest
- Enriches cases with loan principal, overdue amount, DPD and region from the portfolio
- Summary by enforcement stage plus a comparison with the previous date (count and amount)
- **Payment allocation:** money collected via enforcement is allocated across a client's loans in the order that improves portfolio quality the most

**Stack:** Python, Excel. Also packaged as a Claude skill (`mib-hisobot`).
