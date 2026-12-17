# Finance Close Suite (Excel + VBA)

A practice project that automates month-end checks and reports for a **fictional** company, Aurelia Scents Group, with three branches (Hungary, Switzerland, Germany). **All data is synthetic.**

![Dashboard report](dashboard.png)

## The problem
Checking thousands of money records by hand is slow, and mistakes are easy to miss.

## What it does
1. **Cleans** the data: finds empty amounts, amounts typed as text, unknown accounts and duplicates.
2. **Matches** the main ledger against a second record (sub-ledger) and marks differences.
3. **Compares** actual results with the budget and the prior year.
4. **Reports**: a formula-driven dashboard and one PDF per branch.

## Results on the sample data
| Check | Result |
|---|---|
| Rows read | 3,944 |
| Rows with errors | 45 |
| Clean rows | 3,899 |
| Reconciliation breaks | 39 |
| Lines flagged for review | 83 |

## Screenshots
![RunAll result](runall.png)

![Validation log](validation.png)

## How to run (desktop Excel)
1. Download the repository (**Code > Download ZIP**) and unzip it.
2. Open the `.xlsm` file and enable macros. If Windows blocks them, right-click the file, choose **Properties**, and tick **Unblock**.
3. Press `Alt+F8` and run `RunAll`.
4. Run `ExportEntityReports` to create the PDFs.

The VBA code is in the `.bas` files.

## Tools
Excel, VBA, formulas (SUMIFS, COUNTIFS), charts.