# DCF Valuation Model

Value a listed company in Excel and identify which operating assumption deserves the most scrutiny. Start with a blank template, enter dated evidence, and trace the estimate from revenue drivers to cash flow and value per diluted share. The two worked examples show how the same question leads to different models for a warehouse retailer and a chip designer.

## Choose a starting point

| Starting point | Use it for | Open |
|---|---|---|
| Operating company | Three years of history, five forecast years, four configurable revenue streams, linked financial statements, WACC and enterprise DCF | [Blank Excel model](templates/Operating%20Company%20DCF.xlsx) |
| Financial institution or direct equity valuation | Five forecasts of earnings and required equity reinvestment per diluted share. The template discounts distributable cash at the cost of equity | [Equity cash-flow template](templates/Equity%20Cash%20Flow%20DCF.xlsx) |
| Investment memo | A one-page explanation of price, range, reinvestment and the largest tested operating exposure | [Memo outline](templates/valuation-memo.md) |

Use desktop Excel for the native What-If tables. The workbooks contain no macros. The optional input-file workflow uses Python 3.10 or newer and its standard library. It runs offline without an API key.

## Work through an example

| Company and date | DCF / share | Closing price | Valuation range | Largest tested operating effect |
|---|---:|---:|---:|---|
| Costco (COST), 10 Oct 2024 | $268.94 | $893.63 | $225.42–$339.19 | A sustained 0.30-point merchandise margin reduction costs $22.58/share. [Workbook](examples/costco-2024/Costco%20DCF.xlsx) · [Memo](examples/costco-2024/Costco%20valuation%20memo.pdf) |
| Advanced Micro Devices (AMD), 5 Feb 2026 | $150.82 | $192.50 | $128.87–$183.19 | Ten points less annual Data Center growth costs $31.24/share. [Workbook](examples/amd-2026/AMD%20DCF.xlsx) · [Memo](examples/amd-2026/AMD%20valuation%20memo.pdf) · [Inputs](examples/amd-2026/inputs.json) |

Each range spans the WACC and perpetual-growth grid for the base operating case. The downside ranking depends on the size of each tested change. Costco uses a bespoke warehouse and membership schedule. AMD is a complete example of the reusable operating-company template and can be rebuilt from its input file.

Open **Charts** in either example or the operating-company template. The revenue bars and stacked operating-cost columns cover three actual fiscal years (A) and five forecast years (E), in billions of the reporting currency. The WACC pie shows the market-value weights of equity and debt, with the weighted discount rate above it. The enterprise value chart shows discounted forecast cash flows, discounted terminal value and their sum. The figures below the charts link to the model and update when assumptions change.

## Value another stock in Excel

### Try the model with AMD and Costco

Download a worked workbook from the table above and open it in desktop Excel. On **Operating tests**, cell **C5** selects one operating change at a time. Try case **1** in each workbook.

| Workbook | What to trace | Result to reproduce |
|---|---|---|
| AMD | Cut annual Data Center growth by 10 percentage points in every forecast year. Follow the revenue bars on **Charts** and operating income on **Statements**. | Final-year revenue falls from $112.93B to $86.56B. **Valuation** falls from $150.82 to $119.58 per share. |
| Costco | Reduce merchandise gross margin by 0.30 percentage points each forecast year. Follow merchandise costs on **Operating Model** and operating income on **Statements**. | FY2029 operating income falls from $13.42B to $12.35B. **Valuation** falls from $268.94 to $246.36 per share. |

Return **C5** to **0**. Recalculate and open **Checks** to verify that the statements still balance. The AMD example shows how to reuse the general template for a segment-driven business. The Costco example shows how to adapt the revenue build for warehouse openings, comparable sales and membership fees.

### Build your own case

1. **Choose the valuation date and method.** Use the operating-company workbook when trade working capital, operating income and financing debt can be distinguished. For banks or insurers, use the direct-equity sheet and estimate how much equity must be retained to support growth and regulatory capital. For a loss-making or early-stage business, build an explicit path to positive sustainable cash flows before assigning a perpetuity.
2. **Save a copy.** In **Sources & Assumptions**, enter the company, ticker, currency, valuation date, first historical period start and eight fiscal year-end dates. The first three dates are actuals. The next five are forecasts. Put the valuation date between the last actual close and first forecast close. Use the reporting currency throughout, with amounts and shares in millions.
3. **Reconcile the history.** Use the annual filings needed for three balance sheets and three years of earnings and cash flows. Use the latest interim report available on the valuation date to update the bridge and remaining first-year forecast. Record publication dates in **References** and section names in the assumption notes. Cash flow includes restricted cash separately. Enter historical cash dividends and repurchases as negative flows and capital spending as a positive outlay.
4. **Name the revenue streams.** Put up to four business lines in rows 8–11. Enter their volume and price/mix growth assumptions in rows 70–77. For a revenue-only stream, use revenue growth in the volume row and zero for price. Enter zeros in unused streams. For a retailer, volume growth can come from the change in average store count. Costco demonstrates a more detailed build where opening dates and memberships matter.
5. **Set operating and financing assumptions.** Enter margin, operating expense, working-capital days, cash capex, depreciation, intangibles, debt maturities, payouts and tax rates. The note beside each assumption should explain its evidence and calculation. Separate observed management guidance from your estimate. Complete all numeric input cells, including zero when a line does not apply.
6. **Build the equity bridge.** Use an unadjusted closing price and a split-consistent share count. Value funded debt, required operating cash, other investments, minority claims and dilutive awards. Source the risk-free rate, equity risk premium, peer beta and borrowing spread as of the selected date. Use the currency of the cash flows for the risk-free rate and long-run growth.
7. **Test a decision.** Open **Checks** and investigate any nonzero historical or forecast difference. On **Operating tests**, change C5 from 0 to 1–4 to trace each trial through **Schedules**, **Statements** and **Valuation**. Restore 0 and use Excel’s Calculate Now to refresh the tables. Compare the sensitivity midpoint with the headline, inspect the terminal-value share and explain which tested change costs the most per share.

## Rebuild from a version-controlled input file

From the repository root, run the following commands. The first command validates an actual company. The second creates its Excel workbook from the blank template.

```sh
python3 dcf.py check examples/amd-2026/inputs.json
python3 dcf.py build examples/amd-2026/inputs.json outputs/AMD.xlsx
```

For another ticker, initialize an issuer file and fill in its data. Then check and build it.

```sh
python3 dcf.py init AAPL outputs/AAPL.json
# Enter Apple's dated financials, assumptions and sources in outputs/AAPL.json.
python3 dcf.py check outputs/AAPL.json
python3 dcf.py build outputs/AAPL.json outputs/AAPL.xlsx
```

Open the new workbook in Excel, allow it to calculate, and save it to retain the displayed results. The two distributed examples already contain calculated values. The builder writes to a new filename and leaves the input file and template intact.

### Input format

| Key | What to enter |
|---|---|
| `company`, `ticker`, `currency`, `as_of` | Issuer identity, reporting currency code and ISO valuation date. A ticker is a label. Provide the underlying financial data. |
| `history_start`, `period_ends` | First historical period start and eight increasing fiscal year-ends. Use actual fiscal calendars, including 53-week years. |
| `streams` | Four editable stream names. A business with one revenue stream can leave the other three at zero. |
| `inputs` | Each record has a numeric `value`, a `note` and one or two `sources` IDs. Historical values are arrays of three. Forecast values are arrays of five. Market values are scalars. Use 0.05 for 5%. See the [row and unit dictionary](templates/fields.json). |
| `sources` | Each source ID contains a title, publication or observation date and direct HTTP(S) URL. Dates must be on or before valuation. For a model judgment, cite the evidence and explain the estimate in the input note. |
| `filing_detail` | Optional original statement rows. Each contains `line`, `section`, three `values` and one `source` ID. Use JSON `null` for periods a document does not cover. |

The validator checks the revenue breakdown, operating income, net income, assets, liabilities plus equity, CFO, CFI, CFF, restricted cash and opening-to-closing cash. It also checks source dates, debt repayments and terminal growth at every sensitivity corner. To run regression tests from the repository root, use `python3 -m unittest discover -s tests`.

## Valuation conventions

- **Cash flow.** FCFF equals EBIT after normalized tax, plus D&A, less capex and the increase in operating NWC. Stock compensation stays in operating expense. The operating cash reserve enters NWC and is excluded from excess cash.
- **Timing.** The operating-company model discounts at fiscal year-end using actual days divided by 365. It prorates the first year's cash flow and estimates elapsed cash and debt changes. Use the explicit adjustments for seasonality, reported interim results or discrete transactions. Document their sign and calculation.
- **Terminal value.** Next-year NOPAT funds reinvestment at `growth / incremental ROIC`. Discount the remaining terminal cash flow using `WACC − growth`. Test both discount rate and growth. The direct-equity template uses terminal earnings retention of `growth / ROE` and discounts FCFE at the cost of equity.
- **Extending the model.** The general operating template holds noncurrent balances outside PP&E, acquired intangibles and funded debt flat. It assumes no future acquisitions, expensed operating rent, zero extraordinary financing, stable spot shares and a single reporting currency. Add dedicated schedules for material lease financing, NOL utilization, mandated capital, commodity reserves, staged investments or share issuance when the issuer requires them. A high-growth terminal year may require extending the fade period. The two examples' inputs are historical investment cases.

## License

Project code, templates and original analysis are available under the [MIT License](LICENSE). Filings and third-party market datasets are attributed in the workbooks. Their publishers retain applicable rights.
