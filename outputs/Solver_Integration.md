# Native Excel integration and local acceptance

## Solver
1. Windows Excel 365 > File > Options > Add-ins > Excel Add-ins > Go > Solver. Enable automatic workbook calculation. Save a working copy before Solver overwrites formula-linked decisions.
2. Select scenario in `08_SCENARIOS!B4` (1/2/3). Original inputs are supplied in amber. Formula-linked decision cells load the corresponding certified SciPy solution.
3. Data > Solver. Objective `07_OPTIMIZATION!$B$6`, Min. Changing cells `$I$11:$M$40` (150 cells).
4. Constraints: `$R$11:$S$40=0`; `SUM($N$11:$N$40) <= $B$5`; `SUM($T$11:$T$40) <= $D$5`; `SUM($U$11:$U$40) <= $D$5`; `$I$11:$I$40=int`; `$I$11:$M$40>=0`; `$L$11:$L$40 <= $D$11:$D$40`; `$M$11:$M$40 <= $E$11:$E$40`.
5. Solver's constraint dialog needs scalar cells, not typed SUM formulas. The delivered model includes live helper cells B80=SUM(N11:N40), B81=SUM(T11:T40), B82=SUM(U11:U40). Constrain B80<=B5 and B81/B82<=D5.
6. Simplex LP, assume linear model, nonnegative variables; use integer precision and tight tolerance. The engine solves an LP with integer restrictions. Existing decision cells contain formulas; Solver replaces them with values. Restore with Load_Solution.ts before switching saved scenarios, or keep a clean copy.
7. Under original inputs, compare objective with `08_SCENARIOS!H11:H13`, tolerance£0.01. Alternate optimum allocations are permissible. Check all residuals, nonnegativity, integer quantities, lost≤demand, budget and capacity. Save Solver setup with the workbook after local verification. This environment did not execute the native add-in.
8. After any assumption change, re-solve both baseline (uniform allocation policy in Python) and optimized policy for a fair comparison. Existing comparison rows are snapshots. Do not report a new saving from an infeasible or stale baseline.

## Power Query and Power Pivot
Create blank query CleanBundle, paste PowerQuery_Clean.m, replace SourcePath. Then create queries using `= CleanBundle[Accepted]`, `= CleanBundle[Audit]` and `= CleanBundle[DimProduct]`. FactTransactions and dimensions: connection-only plus Add to Data Model. DimDate must contain all days in the source span; add a Date-only column to FactTransactions. Relate DimProduct[StockCode]1:N FactTransactions[StockCode], DimDate[Date]1:N FactTransactions[Date]. Optional Customer dimension uses an explicit Unknown key for missing IDs. Do not infer an actual customer identity.

Add Measures.dax to the Power Pivot calculation area. Validate measures against supplied accepted revenue and invoices before proceeding. Create native PivotTable from Data Model on a new integration sheet: rows DimDate[Month], values Gross Revenue, Return Credits, Net Revenue, Order Count, Net AOV. Insert PivotChart and genuine slicers for product/date/country. Connect slicers to relevant pivots through Report Connections. Product-level order counts must use DISTINCTCOUNT, not summed per-product counts. A slicer connected to a pivot does not automatically filter the existing formula dashboard; either use the pivot dashboard or CUBE formulas after local testing.

## Local tests to finish
Open/save/reopen without repair dialog; calculate full workbook. Modern FILTER/LET/XLOOKUP in Excel365; validate outputs vs supplied report. Move selector through all3 scenarios before and after restoring formula links. Edit a cost/stock/budget input and verify stale/feasible flags. Check chart ranges and scope labels. Run PQ, refresh after one source change, verify exact cleaning parity. Check DAX totals in several filter contexts. Run Solver and compare objective/constraints. Record Excel version, date, checks and any differences in Validation_Report.md. No native feature should be marked tested until those actions succeed.
