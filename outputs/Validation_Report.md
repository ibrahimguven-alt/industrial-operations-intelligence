# Validation Report

## Result
51,097 independent assertions passed; no failed assertion. Saved workbook: 11 sheets, 12 genuine Tables, 6 editable charts and 50,765 formula cells. The count includes cell-by-cell broken-reference checks, not 51097 distinct statistical experiments.

## Executed tests
- Source 541,909-row coverage, exact row identity and cleaning-status partition.
- Independent financial reconstruction, signed raw/accepted/excluded reconciliation, retained negative movements and unique sale invoices.
- Monthly/SKU totals agree with paid source; financial tolerance 1e-6 GBP.
- Complete 364-day panel; 30 SKUs selected exclusively from training.
- MA7/MA28 strict-past reconstruction, SES recurrence, 7-day seasonal naive alignment, future-perturbation invariance, validation-selected methods and held-out test MAE/RMSE/WAPE reconstruction. Croston is metric-reconstructed, but not independently algorithm-reimplemented here.
- Three solved MIPs: separate LP relaxation lower-bound check, integer orders, lost-sales bounds, inventory trajectory, objective reconstruction, budget, receipt-time peak warehouse capacity, fair saving and scenario responsiveness. Feasibility tolerance1e-6; objective tolerance1e-5 GBP.
- Half-unit rounding uses positive half-up in Python to match Excel ROUND; a mismatch found during development was fixed before delivery. Scenario demand multiplies the rounded base period demand in both engines.
- Artifact runtime: every scenario objective and baseline compared to Python, date/product/class filters exercised, SES alpha response tested and changed-input staleness warning verified.
- OOXML CRC/XML parse, exact sheet count, native table/chart objects, chart source formulas, data-validation and conditional-format records, no cached Excel error cells, no #REF! formula references. Workbook archive reopened successfully.

## Modern formulas
Artifact engine evaluated FILTER anchor to [[22423]] and LET budget residual to [[8.97227437235415e-06]]. These are genuine formula objects; desktop Excel365 execution still requires local acceptance. XLOOKUP and structured SUMIFS participated in class and source reconciliation tests.

## Visual checks
Workbook previews and all seven PDF pages are rendered and reviewed during delivery. Details are recorded in visual_review.md. Preview rendering is not an Excel Desktop application test.

## Not tested / not embedded
- Opening, recalculating, saving and reopening in desktop Excel: NOT TESTED here.
- Power Query execution and cleaning parity: external M supplied, NOT TESTED and not embedded.
- Power Pivot/DAX, native PivotTables/PivotCharts/slicers: external measures/setup supplied, not embedded, NOT TESTED.
- Excel Solver add-in: external precise model setup and helper cells supplied; not executed. Real SciPy/HiGHS solves passed independent checks.
- Native What-If Data Tables, VBA: not present. Scenario dropdowns and formula recalculation provide the working alternative. Office Script code supplied but not installed/executed.

## Refresh limitations
Financial summaries, chosen-method evaluation, future forecast rates and scenario comparison are pipeline snapshots. Active Excel costs/feasibility and dashboard filters recalculate. Editing drivers requires a fresh optimization and baseline; saved comparisons do not silently claim new optima. The input-match flag detects cost, stock, cube, penalty, forecast, holding, budget/capacity, demand factor and arrival changes. After Solver replaces decision formulas, restore links before switching saved scenarios.

## Remaining data/model limitations
Duplicate lines may be genuine; sensitivity reported. Sales do not reveal stockouts/latent demand. Annual seasonality unavailable. No observed COGS/on-hand stock/lead times. Safety-stock independence/normality and end-inventory holding proxies are approximations. Capacity and penalty settings intentionally determine prioritization. Scenario delay is a coarse two-period arrival shift, separate from continuous EOQ lead assumptions. Reported savings are simulations, not realized company savings.

## Evidence
Source SHA256: 43465a06f2ccf7c8b5bd2892bc7defb52f97487934fe93b16ae4c3936424676d. See audit.json, analysis.json, forecast_metrics.csv, workbook_tests.json, validation_results.json and compressed row-level audit/backtests. Data source: Chen (2015), UCI Online Retail, DOI10.24432/C5BW33, CC BY4.0.

## Modern Excel update (2026-10-10)
71 additional Artifact runtime assertions passed. A live FILTER/SORT ranking was compared independently with source monthly arrays under all-time, January, AX, one-SKU, NN and reversed-date selections. Invalid dates show Check dates and empty rankings. Unit fill, budget usage and receipt-capacity usage reconcile to all three solved scenarios. Saving is hidden after a driver change or infeasible decision. Financial totals and scenario objective values are unchanged. See modern_excel_tests.json.

The updated dashboard is rendered and reviewed. The seven-page presentation remains the original release overview; its screenshot predates this dashboard upgrade. Native Power Query, DAX, pivots/slicers and Solver remain separate local integration tasks. Modern_Excel_Setup_TR.md gives the Turkish steps. No desktop Excel access or native execution is claimed.


### Final saved-file and preview verification
The final exported XLSX reopened successfully in independent read-only openpyxl inspection and in the artifact calculation/render engine. The Top 5 saved values and KPI ratios matched the checked results. Its native dynamic-array XML metadata was confirmed. The final dashboard preview was visually reviewed with all five ranked products visible. These checks do not constitute execution in the user’s desktop Excel; native Excel refresh, Power Pivot/DAX and Solver integration remain untested.
