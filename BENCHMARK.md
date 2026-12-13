# Benchmark against public repositories

Checked 13 December 2026 against public GitHub projects that take stock or movement tables and write a reconciliation or exception file. This package is the procedure below. It is not a stock system and not a general ledger tool.

| Repository | What it does | Where this package differs |
| --- | --- | --- |
| [apacheclient/generic_inventory_compiler-python-](https://github.com/apacheclient/generic_inventory_compiler-python-) | System quantity versus a physical count, with dollar variance and a severity band. Sample grocery data. Streamlit optional. | This package does not invent a severity. It has no count sheet, so a count variance is named as not run. It does test negative quantity, cost, value, orphans, duplicates, washes, and month-end on the sheets that were supplied. |
| [esbozkurt/stocks-update](https://github.com/esbozkurt/stocks-update) | Updates an on-hand sheet from cargo transactions and appends a history log. | That repo changes the stock file. This package does not write back to the source. The bridge is a labelled difference, not a new on-hand balance. |
| [aniketraj82/Sales-Inventory-Reconciliation-Automation](https://github.com/aniketraj82/Sales-Inventory-Reconciliation-Automation) | Daily sales, inventory snapshot, and warehouse adjustments in SQL, with an exception list. | That workflow needs a sales population and a database. This package stays on the two Excel populations and does not require SQL. |
| [OCHHQ/inventory-management-system](https://github.com/OCHHQ/inventory-management-system) | Operating tracker: items, reorder points, and a dashboard. | That is inventory management. This package does not reorder, forecast, or keep a live stock balance. |
| [MuhannadRVD/-Enterprise-Finance-Reconciliation-Tool-Python-Automation](https://github.com/MuhannadRVD/-Enterprise-Finance-Reconciliation-Tool-Python-Automation) | ERP file versus bank file: match, mismatch, missing, duplicate. | Same shape of workpaper (one Excel file, a status per record) on a different subject. It does not test unit cost, extended value, or inventory month-end. |
| [Araak6587/Financial-Recon-Automation](https://github.com/Araak6587/Financial-Recon-Automation) | Pricing checks, ledger match, and budget variance through SQL and Python. | Broader finance scope, and it needs those extra sources. This package refuses a ledger tie-out when no ledger total was provided. |

Commercial Excel audit add-ins (TeamMate Analytics, ActiveData, CaseWare IDEA) ship large test libraries, Benford tests, and sampling. Those were tried on this package’s own clean, dirty, and forensic folders and left out: Benford marked the clean folder nonconforming and named no line, and a sample of the dirty stock lines missed planted exceptions. This package runs only the twelve tests written above.

On this account, [caats](https://github.com/majidrajpar/caats) is a reusable technique library, [auditdesk](https://github.com/majidrajpar/auditdesk) is fieldwork and reporting, and [gl-outlier-engine](https://github.com/majidrajpar/gl-outlier-engine) is a ledger monitor. None of them is this stock-and-movement workpaper.
