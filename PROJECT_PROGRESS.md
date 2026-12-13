# Project progress handoff

Updated: 2026-12-02

## Current status

- Added independent INR/million display toggles:
  - The recommendation screen opens in normal INR format and provides a light-yellow **Show in millions** / **Show in INR** button at the upper-left above the comments area.
  - The forecast report opens in normal INR format and provides its own light-yellow format button immediately to the right of the report heading; it applies to the report and cost-control comment.
  - Million values use ₹ plus up to two decimal places and an `M` suffix; normal INR values use Indian digit separators.
  - Formatting changes presentation only and does not change workbook values, percentages, forecast formulas, assumptions, or rules.

- A standalone Tkinter recommendation app is implemented in `recommendation_tool.py`.
- The recommendation app can add multiple `.xlsx` workbooks in one file-picker action. Uploaded workbooks expose a Worksheet dropdown; select a pivot-output tab and click **Load worksheet** to follow that sheet's own pivot-cache relationships, regardless of tab/cache part names. If a sheet has no pivot table, the app falls back to its detail rows when the required budget headers are present. Each workbook is analyzed separately; reloading the selected worksheet reads its latest saved contents.
- New Cost Heads are retained from both pivot caches and detail worksheets and appear automatically in the recommendation views. Existing Cost Head aliases remain intact. Unrecognized or blank cost classifications are grouped separately as **Unclassified: [source value]** or **Unclassified**, rather than being dropped or combined with known classifications.
- The bundled workbook still loads from its pivot cache by default; the app does not edit workbook files or control Excel slicers.
- Recommendation variance is recalculated from each pivot-cache record's Budget Amount minus Actual Amount, rather than relying on the separately cached Balance Amount.
- After refreshing and saving the workbook in Excel, use the app's **Reload saved Excel data** button to reread the saved pivot cache and recalculate comments. This is a reload from the file, not a live Excel connection.
- Selecting a specific Month and CostCenter preserves the previous month-specific comments, variance metrics, and highlighting.
- The recommendation screen keeps its existing single Month + CostCenter view and also supports its existing **All months** + **All cost centers** overall view.
- Partial-All recommendation scopes are enabled: one month + All cost centers uses monthly totals and shows the two largest same-direction cost-center variances; All months + one cost center uses annual totals and shows the two largest same-direction month variances. These concise comments omit Fixed/Semi-Variable/Variable explanations. All/All and specific month + center comments remain unchanged.
- The overall view presents a styled **ANNUAL BUDGET REVIEW** context heading and more explanatory category summaries with the signed variance, up to two leading contributors, an interpretation, and a practical improvement suggestion. Specific Month + CostCenter comments are unchanged.
- The overall view uses the newly agreed short positive/negative bands and red/blue emphasis. It shows the actual percentage only when the rounded variance is over 100%; threshold-band labels are not displayed.
- The special overall recommendation applies at a rounded 100% or above. Negative results call for an independent review; positive results recommend confirming service needs and scaling the effective approach.
- Overall comments use expense-specific wording and include the signed total variance plus up to two same-direction month/cost-center contributors, with their amounts and follow-up suggestions.
- In the overall view, expense labels remain bold and only comment text receives red/blue emphasis. The original specific Month + CostCenter view retains its prior layout, comments, metrics, and highlighting.
- A separate **Open Forecast** flow has been added; it leaves the recommendation screen and behavior intact.
- The forecast input page accepts independent multi-select month and cost-center scopes, signed Control Overspending and Expand Activity rates, and inflation rates by classification. Users can select one month with several centers, several months with one center, or any combination; each **All** option can be selected independently, but only by itself in its list. Manual adjustment rates must be from ±1% to ±1000%; an automatic +0% is permitted only for a missing or exact-zero Control trend. Inflation must be 1%–50%; untouched blank fields use 8%. An invalid inflation entry produces a warning naming its classification, is cleared, highlighted red, and requires a manually entered valid correction before Next is enabled. Inflation is always applied after the signed adjustment.
- **Control Overspending** compares selected months with their immediately previous months for the same selected cost centers and expense. For multiple comparisons, the suggestion is pooled as total change divided by total previous actual spend, so larger prior-month spend contributes proportionally. January alone uses +20%; January is skipped in multi-month comparisons; a broken comparison uses +10%; no usable trend autofills +0%. The accepted or manually entered rate is applied directly to the selected month × cost-center scope's workbook Actual Amount: positive increases it, negative decreases it. The trend suggestion is not applied separately.
- **Expand Activity** continues to start from the workbook's Estimated Budget (pivot source `Budget Amount`) and keeps its existing signed-rate calculation and expense-specific suggestions. The workbook's Actual budget maps to pivot source `Actual Amount`.
- Recommendation percentages are displayed with at most two decimal places. The **Autofill recommendations** button fills blank fields immediately while preserving any manual entries. Generated nonzero recommendations are clamped to the allowed ±1%–±1000% range without changing their sign; a missing or exact-zero Control Overspending trend fills as +0%. The **Next** button still prompts about empty fields and uses the same clamped recommendations if accepted. Autofilled values remain editable. Invalid manual adjustment rates are highlighted red, keep Next clickable, and trigger a repeated combined warning identifying each section and expense until corrected.
- A confirmed **Clear adjustment percentages** button removes manual and autofilled values from both adjustment sections for the selected scope, including the All+All scope, while leaving inflation inputs and inflation correction state untouched. **Autofill recommendations** is blue; the clear button is light red.
- Changing either multi-select scope clears both adjustment sections and inflation inputs so the new scope starts fresh; blank inflation again uses the 8% default.
- Returning from a forecast report restores the submitted month and cost-center selections and retains the entered adjustment, inflation, and emergency-cost values. Manually changing the scope still clears inputs as before.
- The forecast report groups expenses by classification and displays forecast estimated budget, forecast actual budget, variance, variance percentage, and a directional variance bar, plus a Grand Total row. Variance is Actual − Estimated; zero estimated budget leaves the percentage and bar blank.
- The Forecast input page has an optional, non-percentage Emergency Cost amount. Blank or zero leaves the existing forecast unchanged. After all existing expense forecasts are calculated, available positive underspends are reallocated from the largest underspending expense first into an Emergency Cost line's estimated budget; donor actual forecasts and all adjustment percentages remain unchanged. The full emergency amount is included in actual forecast spending, the total estimated budget is conserved, and any uncovered amount appears as an overspend. Zero emergency estimate leaves its variance percentage blank. The cost-control comment notes the amount transferred from each expense and any uncovered amount. The feature follows the selected month/cost-center scope and resets when that scope changes.
- A separate **Generate cost-control comment** button adds a comment below the report table. It compares each classification/expense forecast actual with the matching base-period Actual Amount for the selected scope, ranks up to two largest underspends and overspends by amount, and reports cost control achieved when the top underspends exceed the top overspends. Favorable underspends are blue; unfavorable overspends are red. The existing forecast table and its variance definition are unchanged.
- The cost-control comment also states the forecast bottom-line actual, compares it with the matching base-period actual total, and explains whether the bottom line is above or below the base actual. Each expense driver displays both its forecast actual and base-period actual amounts.
- The Forecast input page provides **Autofill recommendations**, **Clear adjustment percentages**, **Next**, and **Cancel**. **Next** opens the report in the app; the report is not exported to a new Excel file.
- Forecast calculation and input validation are covered by `test_forecast.py`.
- Verification passed: all 84 recommendation and forecast tests, Python syntax checks, and Tkinter smoke tests covering Autofill, clear confirmation, preserving inflation values, button colors, scope reset, adjustment warnings, inflation correction, multi-select weighted recommendations, report scope labels, and the cost-control comment button and colors. Recommendation tests also cover dynamic Cost Heads and separately rendered unknown/blank classifications in both annual and month views. Return-scope tests cover preserving multi-select month/cost-center selections and falling back if saved values are unavailable. Partial-All recommendation tests cover concise comments and top same-direction positive/negative drivers by center or month. Emergency-cost tests cover largest-underspend-first transfers across multi-month/multi-center scope, partially covered emergency costs, no available underspend, optional blank behavior, and input validation. The loaded workbook contains 12 months and 6 cost centers; estimated and actual totals agree with the pivot summary.
- The GUI is not currently running; launch it with the command below.

## Files

- `recommendation_tool.py` — desktop GUI and pivot-cache calculations.
- `test_recommendation_tool.py` — recommendation regression tests.
- `forecast.py` — forecast calculations, input validation, and forecast UI.
- `test_forecast.py` — focused forecast tests.
- `main.py` — source of the previously agreed recommendation wording and rules.
- `Copy Of Automation Budget (1) 1.xlsx` — original workbook; left unchanged.

## Run the app

In PowerShell:

```powershell
& 'C:\Users\khus0\AppData\Local\Programs\Python\Python315\python.exe' 'C:\New-budget\recommendation_tool.py'
```

## Next session

Review the forecast report and generated cost-control comment with the user, especially the base-period comparison and top-two assessment wording. Rerun `python -m unittest -v test_recommendation_tool.py test_forecast.py` after further changes.
