# MarginPulse 360 — Sales & Profitability Intelligence Command Center

**Portfolio case study · Synthetic US office supplier · January 2023 to December 2025 · USD**

## Project summary

I built an Excel command center that reconciles line-level sales, direct costs and gross profit across a fictional office supply business. It compares growth, discounts, product mix and customer profitability. The central decision is where to protect margin without giving up healthy revenue. In the approved simulation, four products generated **$735,056.58 in sales and a combined $133,514.51 gross loss**.

The dataset, customers and results are synthetic. Reported changes are properties of the simulation. No company implemented these recommendations and no financial impact is claimed.

**Skills demonstrated** include Excel Tables, structured references, typed dates, order-level deduplication, SUMIFS, COUNTIFS, AVERAGEIFS, INDEX/MATCH, conditional formatting, validation lists, six editable charts, cost reconciliation and statistical profiling. The companion files demonstrate a reproducible Power Query transformation and VBA for desktop PivotTables and slicers. The supplied .xlsx is macro-free.

## Start here

1. Open **MarginPulse_360_Command_Center.xlsx** in desktop Excel. Use **Formulas > Calculation Options > Automatic**. Allow the initial recalculation to finish. The workbook has about 449,000 formulas.
2. On **Dashboard**, use the yellow cells in row 6. The control values are Year, Region, Category, Segment, Product, Customer ID and Order status. Each accepts one value or All. The original scope is Completed with the first six set to All. Customer IDs avoid ambiguous names. The filter list is on Calculations, columns G–M.
3. Read the six cards, then compare the monthly trend and annual totals. Use the market and product charts to identify a source of change. Look for low margins on the discount scatter plot. Each point represents an observed discount rate, with the sum of profit divided by the sum of sales at that rate. Missing rates repeat an existing point so they do not create false zero margins.
4. Try Year **2025** with the other five dimensions at All and status Completed. Expect sales of **$3,296,825.56** and gross profit of **$693,209.80**. Clear Year, then select **Standing Desk**. Expect sales of **$324,885.03** and a gross loss of **$56,302.46**. Return Product to All. A zero-line message means the filters have no overlapping orders.
5. Use **Ctrl+G** to jump to the cell references in this guide. Inspect the formula bar for the exact Excel implementation. Calculations and chart inputs recalculate with the selectors. The Insights text and annual customer acquisition comparison document the fixed original baseline. The status comparison deliberately ignores the status selector.
6. The 36-month calendar stays in place. A single-year selection has zero selected sales outside that year. Leave Year at All to compare growth. A visible zero on an unselected period is not evidence of no company activity. Use the order status filter carefully. Noncompleted statuses show the original value at placement, before refunds.

## Phases 2–10

| Phase | Completed | Assumptions and findings | Remaining work or decision |
|---|---|---|---|
| 2 · Cleaning plan | Defined exact-copy, label, date, amount and eligibility rules. | Invalid required inputs stay in the dataset. A zero discount is real. | No decision needed. Rules applied in Phase 4. |
| 3 · Architecture | Separated source, transaction model, metrics, ten reporting views, dashboard, insights and controls. | Eight sheets share one approved source. | No decision needed. |
| 4 · Data preparation | Created tblRawData and tblCleanedData with traceable source rows and an M implementation. | Two outliers also have an invalid input. Eligibility overrides the visible class. | Re-run M in Excel only if a refreshed source is needed. |
| 5 · KPIs | Built 30 live metrics and an annual customer history block. | Gross profit excludes overhead. Distinct orders follow the current selection. | No decision needed. |
| 6 · Reporting views | Built all ten formula views and a companion module for shared native PivotTables. | 11 native tables allow separate top and bottom rankings. | Native build and timing require desktop Excel. |
| 7 · Dashboard | Added six KPI cards, six native charts, seven validation lists and one-page landscape print settings. | Completed orders are the default. | Desktop layout and input interaction remain target-device checks. |
| 8 · Insights | Quantified revenue, product and account risks, discount associations and outlier sensitivity. | No causal or realized impact is inferred. | Three proposed experiments are listed below. |
| 9 · Control testing | Compared the source with all raw fields, checked transaction keys, reconciled figures and inspected formulas and chart ranges. | Desktop Excel and Power Query execution were unavailable. | Desktop-specific controls remain Review. |
| 10 · Portfolio package | Completed this case study, data dictionary, interview answers, code and resume bullets. | All metrics refer to the fictional case study. | No further decision needed for the supplied scope. |

## Phase 2 and Phase 4 detail

### Cleaning and exception log

| Source condition | Count | Treatment |
|---|---:|---|
| Source rows and columns | 50,000 × 20 | Preserved original fields as text in tblRawData, A1:T50001. Blank CSV fields are empty cells. No formulas. |
| Blank rows, blank columns, conflicting order-line keys | 0 each | No exclusions. |
| Extra full-row copies | 80 | Kept the first occurrence across all 20 original fields before normalization. Retained 49,920 unique transaction keys. |
| Label defects | 48 spelling, 60 spacing or case | Standardized labels using the simulation reference. For example, Soth became South. Product acronyms were retained. |
| Non-ISO dates | 24 | Parsed unambiguous MM/DD/YYYY dates and displayed typed Excel dates as yyyy-mm-dd. |
| Invalid or blank dates | 12 invalid, 8 blank | Left the typed date and dependent calendar fields empty. Source Row preserves the original value. |
| Missing fields | 116 | Rebuilt 18 missing amounts from valid components. The other 98 required inputs remained missing and ineligible. This includes the 8 blank dates above. |
| Nonnumeric entries | 36 | Converted 6 instances of “two” to 2. Rebuilt 10 malformed amounts. Left 20 unusable numeric inputs blank and excluded. Rebuilding amounts after quantity conversion changed four of those six lines. |
| Quantities | 12 zero, 9 negative | Preserved those input quantities and prevented their use in totals. Returns have an explicit status. |
| Invalid discounts | 14 | Left original rates intact. Blocked sales and profit where the rate was outside 0–100%. |
| Deep discounts | 136 | Values above 50% through 100% receive an audit note. This is a screening threshold, not an error rule. |
| Amount differences | 15 sales, 12 cost, 38 profit | Rebuilt sales and direct cost from valid inputs, rounded to cents, then subtracted cost from sales. The original reported values remain available in Raw_Data. |
| Statistical outliers | 870 | Preserved the original Phase 1 membership and reviewed it separately from eligibility. |
| Irrecoverable records | 165 | Retained and excluded through KPI Eligible = 0. The total is 98 missing inputs + 20 invalid numeric inputs + 12 impossible dates + 21 nonpositive quantities + 14 invalid discounts. |

**Why filter on KPI Eligible?** The four mutually exclusive visible classes are 48,657 Valid, 230 Cleaned, 870 Outlier - Review and 163 Invalid - Excluded from KPIs. Two of the 870 outliers are also ineligible. CSV row 3033 has no segment and row 9921 has an impossible date. Each has the invalid reason in Audit Note. The outlier and invalid-input tests overlap. Filtering on the label alone would admit two bad lines.

**Statistical rule.** On the first copy of each line, require original numeric inputs, a positive quantity and unit values, a valid discount and agreement on all three original amount tests. For 49,746 qualifying lines, calculate inclusive quartiles separately by product for quantity, unit price, unit cost, sales, cost and profit. A value below Q1 − 3 × (Q3 − Q1) or above Q3 + 3 × (Q3 − Q1) is flagged. Equality is inside the limit. Missing nonfinancial fields can coexist with this screen. The M code tests the original numeric fields for screening, so repaired totals and converted text quantities do not change the original comparison population.

**Reconciliation.** The 49,920 lines include 165 ineligible lines and 49,755 eligible lines. Of these, 46,039 are Completed, 1,942 Returned, 1,543 Cancelled and 231 Pending. There are 817 eligible completed outliers, 24 cancelled, 22 returned and 5 pending outliers. The remaining two are ineligible. Outlier sales were $930,953.38, or 10.31% of completed sales, and profit was $178,135.28. Excluding them for sensitivity only leaves $8,096,578.40 in sales, $1,703,145.82 gross profit and 21.04% margin, an increase of about 0.20 percentage points.

### Data dictionary

One record is one product line within an order. The original header is on row 1. The 20 source fields A–T have the same names on both data sheets. Types below refer to Cleaned_Data. Raw_Data retains the original strings.

| Column | Field | Meaning and type |
|---|---|---|
| A | Order ID | Synthetic text order identifier. Repeats for multi-line baskets. |
| B | Line Number | Positive whole number within the order. |
| C | Order Date | Excel date of order placement. |
| D | Customer ID | Stable account identifier used for customer counts. |
| E | Customer Name | Fictional account label. |
| F | Segment | Small Business, Enterprise, Education or Nonprofit. |
| G | Region | Midwest, Northeast, South or West. |
| H | Sales Channel | Online, Store or Account Manager. |
| I | Product ID | SKU identifier. |
| J | Product Name | Standardized catalog label. Each of the 100 products has one name. |
| K | Category | Technology, Furniture, Office Supplies, Facilities or Breakroom. |
| L | Subcategory | Product group within its category. |
| M | Quantity | Units on the line. |
| N | Unit Price | Price before discount in USD. |
| O | Unit Cost | Direct cost per unit in USD. |
| P | Discount | Fraction of the list price deducted. 0.15 is 15%. |
| Q | Sales Amount | Units × unit price × (1 − discount), rounded to cents. |
| R | Cost Amount | Units × unit cost, rounded to cents. |
| S | Profit Amount | Line sales minus line cost in USD. |
| T | Order Status | Completed, Returned, Cancelled or Pending. |
| U | Transaction Key | Order ID concatenated with a hyphen and Line Number. |
| V | Year | Calendar year as a whole number. |
| W | Quarter | Calendar quarter Q1–Q4. |
| X | Month Number | Month 1–12 for sorting. |
| Y | Month Name | English month name. |
| Z | Year-Month | Sortable YYYY-MM text key. |
| AA | Week | ISO week number. Use Order Date for cross-year ISO week analysis. |
| AB | Profit Margin | Line profit / line sales if defined. Never average this field for portfolio margin. |
| AC | Discount Band | Zero, then (0,10%], (10%,20%], (20%,30%], (30%,40%], (40%,50%] and above 50%. Labels reflect the file’s 5-point increments. |
| AD | Data Quality Flag | Valid, Cleaned, Outlier - Review or Invalid - Excluded from KPIs. |
| AE | Outlier Flag | Independent statistical review indicator. |
| AF | KPI Eligible | Binary gate for completeness, date validity, valid financial inputs and positive units. |
| AG | Audit Note | Corrections, unresolved issues and review tags. |
| AH | Source Row | Original CSV row including header offset. |
| AI | Order Entry | 1 on the first eligible line per order, otherwise 0. |
| AJ | Category Entry | 1 on the first eligible line per order and category. |
| AK | Product Entry | 1 on the first eligible line per order and product. |
| AL | First Completed Year | Earliest eligible completed order year for the account in this dataset. |
| AM | In Scope | Live 1/0 matching eligibility and all seven dashboard filters. |
| AN | Order Count | Live distinct-order credit under the selected product and category. |
| AO | In Context | Live 1/0 for eligibility and the first six selectors. Used for status comparisons. |

## Calculation and reporting conventions

The most useful control is **$9,027,531.78 − $7,146,250.68 = $1,881,281.10**. There were 152,030 units, 23,795 distinct completed orders and 6,565 active accounts. Gross margin was 20.84%, average selling price was $59.38, average order value was $379.39 and mean line discount was 11.74%. An order split across multiple selected products receives one order credit. Category and product counts can overlap across groups and must not be summed to get total orders.

| Question | Excel implementation |
|---|---|
| How much was sold? | `=SUMIFS(tblCleanedData[Sales Amount],tblCleanedData[In Scope],1)` |
| How many lines were selected? | `=COUNTIFS(tblCleanedData[In Scope],1)` |
| Average line discount | `=IFERROR(AVERAGEIFS(tblCleanedData[Discount],tblCleanedData[In Scope],1),"")` |
| Average basket and realized price | Calculations C11 divides sales by C9 orders. C12 divides sales by C10 units. |
| Weighted margin | `=IF(C6=0,"",C8/C6)` in Calculations. Negative margins are valid. |
| Customer frequency | The full account table sums distinct order credits. Active accounts have at least one. Repeat accounts have at least two. |
| Best and weakest products | INDEX/MATCH retrieves ranks based on gross profit or aggregate margin, with deterministic ties. Only selling products are eligible. |
| Growth | Current / prior − 1 for positive comparable bases. Use the All-years view. A missing or nonpositive base is left blank. |
| Sales concentration | Top ten customer sales divided by selected sales. Contribution by product uses that same denominator. |

### Ten views in PivotTables

| View | Go to | Rows and values | How to read it |
|---|---|---|---|
| 1 | B6 | Year-Month, sales, profit, margin, orders, units, MoM and YoY | Chronological. Compare matching months. |
| 2 | B45 | Region and the same additive measures | Check sales against weighted margin. |
| 3 | B52 | Category totals, mix and discount | Compare revenue contribution with gross profit. |
| 4 | B61 | Products, annual sales, growth, contribution, ranks | Column N marks losses and high-sales risks. Columns O–R feed the rankings. |
| 5 | B300 | All account IDs, sales, profit, margin, distinct orders and frequency | Use the table filters. The leading accounts appear at B252. |
| 6 | B164 | Discount bands, sales, profit, margin and lines | B234 contains the scatter data by exact rate. |
| 7 | B174 | Status and value at placement | Compares all statuses under the other six filters. |
| 8 | B181 and B194 | Top and bottom ten products by gross profit | The revenue ranking starts at B265. |
| 9 | B207 and B7001 | First ten and full list of products with negative profit | Ascending gross profit. |
| 10 | B221 | Annual sales, profit, orders and growth | Set Year to All for comparisons. Segment detail starts at B227. |

The active dashboard selectors are the filters for every formula view except the status comparison described above. Year columns appear on the product view. The other blocks put measures across columns. Rates and order totals recompute from their inputs. A high-sales mix warning uses at least the equal-share benchmark and below-portfolio margin, for example at least 1% of sales among 100 products. A product with mean line discount above 20% receives a separate discount screen. Loss takes priority in the visible product review label.

## Evidence and recommended decisions

### Five findings from the original completed-order view

1. **Annual growth slowed, while profit recovery accelerated.** Revenue rose from $2,551,857.76 in 2023 to $3,178,848.46 in 2024 and $3,296,825.56 in 2025. In 2025 order count increased 5.99%, average basket value fell 2.15%, sales grew 3.71% and gross profit grew 9.39%. Margin recovered from 19.93% to 21.03%. Track orders and basket value separately. December 2024 was strongest for both sales ($365,334.78) and gross profit ($71,881.15). February 2023 was weakest at $163,246.41 and $36,375.55. December 2025 sales fell 3.04% from November but profit rose 9.37% and orders fell 5.12%. December sales were down 14.77% year over year. Three annual cycles are insufficient to infer durable seasonality.
2. **Product volume concealed losses.** Executive Chair led both sales ($385,743.97) and profit ($91,314.16), yet its 2025 sales were 36.91% below 2024. Across all products, 38 declined. Standing Desk ranked third by sales, but lost $56,302.46. Network Switch had the lowest aggregate margin at −19.77%. Verify outliers and costs before discontinuing any line.
3. **Regional and category leadership differed from margin leadership.** South led sales ($2,834,808.16) and profit ($518,201.31), yet had the lowest regional margin (18.28%) versus 22.27% in West. No region lost money. Technology delivered $3,005,367.63 in revenue and $485,245.32 in gross profit. Office Supplies produced a higher 35.80% margin. Compare similar accounts and product mixes before changing geographic targets.
4. **Repeat buying coexisted with unprofitable accounts.** There were 5,257 repeat customers (80.08%) and 1,308 one-order customers. Accounts averaged 3.62 orders and $1,375.10 in revenue. First-observed completed customers numbered 3,715 in 2023, 1,698 in 2024 and 1,152 in 2025. West Lane Studio led sales at $50,533.57. The top ten generated $260,017.28 or 2.88%. Of 6,565 accounts, 259 were loss-making. Small Business led segments with $994,015.84 gross profit. Enterprise earned $329,615.86 at a lower 17.81% margin. Review negative contracts by product and verify exceptional charges.
5. **Heavier discounts coincided with thinner margins.** The zero-discount group earned 33.00%, the 21–30% band earned 0.40%, and the 31–40% band earned −16.18%. Above 30%, $270,576.54 of sales produced a combined $58,971.17 gross loss. The Pearson correlation between line discount and line margin was −0.625. The formula mechanically lowers revenue as discount increases. Differences in volume, product mix and costs may also matter. Correlation does not prove causation. There is insufficient evidence to conclude how much demand would change under a discount cap.

| Loss-making product | Sales | Gross profit | Margin | Mean line discount |
|---|---:|---:|---:|---:|
| Standing Desk | $324,885.03 | −$56,302.46 | −17.33% | 20.72% |
| 34-Inch Wide Monitor | $242,785.68 | −$44,506.08 | −18.33% | 21.59% |
| Network Switch | $126,104.45 | −$24,929.42 | −19.77% | 21.72% |
| Soap Dispenser | $41,281.42 | −$7,776.55 | −18.84% | 22.27% |

### Three actions for management

| Owner | Proposed action | Evidence and decision criterion |
|---|---|---|
| Merchandising and procurement | Audit flagged unit costs and price overrides on the four negative products. Compare supplier quotes and test revised prices. | The four products lost $133,514.51. Keep changes only if total gross profit improves after volume effects. |
| Sales operations | Pilot additional approval above a 20% discount in matched account groups. Capture quote acceptance as a new field. | The 21–30% band was nearly break-even. Track conversion, units, revenue and gross profit per quote together. |
| Regional account leaders | Review the South by product and segment, starting with recurring loss accounts. Check contract exceptions before adjusting targets. | South trailed West by 3.99 percentage points of margin. Compare matched margins, repeat orders and retention. |

## Desktop Excel automation

The .xlsx already contains standard Excel Tables, formula views, filter lists and six native charts. It has no embedded Power Query connection, VBA project, native PivotCache or slicer objects. The two companion source files are readable text. The companion ZIP also contains Cleaning_Log.csv, a row-level ledger of all 1,460 originally flagged records. Filter Disposition to isolate the 80 exact copies and their retained row numbers. The optional Excel routines are designed for a copy in current 64-bit Windows desktop Excel. No add-ins, external data connections or Excel 365 spill functions are required for the base workbook. Desktop execution and a sub-two-minute completion time have not been verified.

### Build the native views

1. Extract the companion ZIP. Review **MarginPulse.bas**, then open the workbook and choose **File > Save As > Excel Macro-Enabled Workbook (*.xlsm)**. Keep the .xlsx as the baseline. Use your organization's normal macro permissions.
2. Press **Alt+F11**. Select this workbook in Project Explorer. Choose **File > Import File**, select **MarginPulse.bas**, then choose **Debug > Compile VBAProject**. If pasting into Insert > Module instead, omit the first line beginning with `Attribute VB_Name`.
3. Return to Excel and press **Alt+F8**. Run **BuildMarginPulse** once. The routine uses one shared cache from tblCleanedData. It leaves existing formula sheets intact and adds Native_Views and Native_Filters. The module reports elapsed time after the build. The native reports use KPI Eligible = 1 and initially select Completed.
4. **Native_Filters** contains Year, Region, Category, Segment, Product Name, Customer ID and Order Status slicers. Every slicer connects to all 11 PivotTables. The top and bottom lists are separate implementations of view 8. Use the links to jump from the slicers to a report. The native status report follows the status slicer, so clear it to compare all statuses.
5. For a connection test, select Year 2025 and observe $3,296,825.56 in the regional grand total with Completed selected and every other slicer clear. Right-click any slicer and choose **Report Connections** to check all 11 tables. Clear Year before comparing annual growth. The native discount report sorts its text bands alphabetically, so use the formula view for the intended numeric order.
6. The seven slicers update the native PivotTables. For the six existing charts, use **Alt+F8 > SyncDashboard** after choosing a single value or clearing each slicer. Multiple selections are valid in native views but cannot be copied to single-choice dropdowns. Changing the dropdowns does not write back to native slicers.
7. The native layer uses sum of revenue, sum of gross profit and a calculated ratio of those sums. Year-over-year values compare contiguous visible years. For distinct orders and customers use the formula dashboard, which accounts for the multi-line grain. The PivotCache is shared across the reports. After a data update, right-click a native table and choose **Refresh**. If your version of Excel cannot create a slicer or calculated field, the macro identifies the failed step. Reopen a fresh copy before rerunning.


### Optional native PivotCharts

To create an additional linked chart, click in a generated PivotTable on Native_Views and choose **PivotTable Analyze > PivotChart**. Pick **Line** for monthly sales, **Clustered Bar** for regions or products, and **Clustered Column** for category or year. Choose **PivotChart Analyze > Field Buttons > Hide All**. These charts inherit the source PivotTable's slicer connections. For a two-series view, use a copy of the report with just Sales USD and Gross profit USD in Values. Excel PivotCharts do not support XY scatter. Retain the standard, range-linked scatter chart on Dashboard.

### Reproduce the cleaning in Power Query

1. Open the macro-enabled copy, or a fresh .xlsx copy for a code-only audit. In **Data > Get Data > From Other Sources > Blank Query**, choose **Home > Advanced Editor**. Select all and paste the full text of **MarginPulse_Clean.pq**. Name the query **qMarginPulseClean**. Its only source is `Excel.CurrentWorkbook(){[Name="tblRawData"]}[Content]`.
2. Choose **Close & Load To > Table > New worksheet**. Name the new sheet **PQ_Staging**. Select its table, use **Table Design > Table Name** and enter **mpStage**. The M query returns 49,920 data rows and 38 columns, corresponding to Cleaned_Data A:AL. AM:AO are dashboard-dependent formulas owned by Excel. Allow the query to finish before the next step.
3. Confirm 49,920 unique keys, 870 outlier labels, 165 ineligible records and 46,039 eligible completed lines. For a one-click transfer in the macro-enabled copy, run **ApplyVerifiedStaging**. It rejects mismatched headers, duplicated keys, or totals outside this approved baseline. It writes the input blocks only. It never modifies tblRawData. The source controls are specific to this simulation.
4. For a manual transfer without macros, save a copy, remove any active table filters and confirm both tables have the same row and column order. In the sheet loaded starting at A1, copy **A2:P49921**, **T2:T49921**, **V2:AA49921** and **AC2:AL49921** separately. Use **Paste Special > Values** into the identical ranges in Cleaned_Data. Leave Q:S, U, AB and AM:AO intact. Do not paste entire rows over the formulas.
5. Press **Ctrl+Alt+F9**, allow Excel to complete calculation, then inspect **QC_Checklist**. A later **Data > Refresh All** updates staging. Wait for completion, then transfer the verified results again. Refresh any optional native cache afterward. Keep the original CSV unchanged.
6. This procedure reproduces the approved file. A new period, customer population, product catalog or changed row count requires rebaselining the fixed category lists, calendar, empirical controls and customer ranges. Do not treat the original profile as the truth for a new source.

## Quality control

| Control | Result | Evidence |
|---|---|---|
| Source unchanged | Pass | SHA-256 `06ed80369145ba7449eb64d35cb3460f3a04f81cb8d0c7a9c8361e02453c2390`. All 1,000,000 data fields compared to the CSV. |
| Keys and duplicates | Pass | 50,000 input rows − 80 copies = 49,920 distinct line keys. |
| Dates and invalid values | Pass | No blank or out-of-period dates in eligible records. All 165 unresolved lines remain available. |
| Outliers | Pass | 870 review labels. 817 included in the completed baseline. |
| Sales and profit | Pass | Dashboard revenue and profit equal the independent line totals. Direct cost reconciles to the cent. |
| Distinct order and customer counts | Pass | 23,795 orders and 6,565 accounts independently counted by ID. |
| Denominators and formatting | Pass | Portfolio margin divides gross profit by sales. Average order value divides sales by matching distinct orders. Currency is USD. |
| Native charts and tables | Pass | Six standard chart parts with linked series, seven data-validation lists, three named Excel Tables and eight worksheets. |
| Cached results and recalculation | Pass | Checked 449,148 formulas and reconciled the source independently. Used a headless LibreOffice compatibility pass on disposable copies with cached results removed. The delivered file was not resaved in LibreOffice. |
| Seven-selector stress test | Pass | On a forced recalculation of a test copy, Year 2023, Midwest, Furniture, Small Business, Standing Desk, C-06516 and Returned select one line. Sales $476.09, cost $495.40, gross loss $19.31. Only selling regions and categories enter rankings. |
| Desktop interaction | Review | Test the seven dropdowns on the intended Excel installation. Verify font scaling and one-page print preview. |
| Native pivot and query automation | Review | M and VBA are companion code. The desktop runtime and macro speed have not been tested. |
| Returns and causal claims | Review | Gross booked economics only. No refund ledger, overhead, observed demand experiment or real business outcome. |

## Resume bullets

- Built MarginPulse 360 using Excel Tables, structured references and formula controls to analyze 50,000 synthetic sales records, resulting in 49,920 distinct transaction lines and an auditable exclusion trail for 165 unresolved records.
- Built an interactive profitability dashboard using six Excel charts, seven filters and ten formula-driven views to analyze product economics, resulting in the identification of four simulated loss-making products with $133,514.51 in combined gross losses.
- Built a customer and discount analysis using SUMIFS, COUNTIFS and INDEX/MATCH to analyze 23,795 simulated completed orders, resulting in an 80.08% observed repeat-customer rate and a quantified $58,971.17 gross loss on discounts above 30%.

## Interview questions and answers

**1. How did you prevent duplicate orders from overstating revenue and order counts?**  
I compared all 20 fields before standardizing anything and dropped only 80 extra full-row copies. The order and line number identify a transaction. I counted one eligible line per order, switching to the order-category or order-product marker when that filter was selected. I independently matched the resulting 23,795 orders to distinct IDs.

**2. How did you handle missing values and potentially valid outliers?**  
I recovered values only when the original inputs supported a unique answer. I rebuilt 18 blank financial outputs and converted six unambiguous text quantities. I retained 165 unresolved lines outside KPIs. The outlier indicator is independent of eligibility. Excluding all flagged completed lines would have raised reported margin by about 0.20 percentage points.

**3. Why is the overall profit margin different from an average of row margins?**  
A $20 line and a $20,000 line should not receive the same weight in a portfolio margin. I divided $1,881,281.10 of gross profit by $9,027,531.78 of sales, producing 20.84%. The same rule applies to every segment and discount band.

**4. What would you tell a sales director who wants to ban deep discounts?**  
The data show that transactions above 30% discount lost $58,971.17 in aggregate. They do not show how customers would respond to a higher price. I would first check exceptional costs, then test an approval threshold against comparable accounts and track gross profit per quote, conversion and unit demand.

**5. How would you move this workbook toward production?**  
I would obtain actual invoice, refund, freight and contribution-cost fields, agree on revenue recognition and ask data owners to validate the exceptions. I would replace the fixed simulation checks with versioned source totals, expand the calendar and dimension lists, test query refresh on new cohorts, and confirm slicer connections and calculation performance on the intended desktop.
