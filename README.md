# Project Friday: BESS revenue and project finance model

A project finance model for a standalone Battery Energy Storage System (BESS) in California: 30 Tesla Megapack 2 XL units, 29.4 MW / 117.5 MWh, at CAISO node ADCC_2_N001. In the industry, a specialist consultant normally forecasts the revenue. Here it comes from a Python dispatch simulation over three years of real CAISO prices. The Excel model turns that revenue into a full project finance case: construction, senior debt, tax, ITC sale, tax equity, eight scenario cases and integrity checks.

This is a portfolio project, not a live deal or an investment recommendation.

![Annual revenue stack, Base case](docs/revenue-stack.png)

## The project

- **Size and cost:** a small-to-medium facility for its area. Total uses at COD are about **$65M**, including about $59M of capex, capitalised interest, financing fees and reserve funding.
- **Timeline:** construction through COD in January 2028, then a **22-year operating life**.
- **Debt:** senior debt of about $31M (47% of total uses), a 12-year tenor at 7.5%, and a 1.30x DSCR covenant. It has a DSRA, a maintenance reserve and a cash reserve.
- **Tax:** a **40% investment tax credit** on eligible capex, sold at a discount shortly after COD. Most capex also qualifies for bonus depreciation, which creates a large NOL carried forward against later income.
- **Tax equity:** the project can instead be financed through a **partnership flip**, which has its own tab. The investor is sized to hit its target IRR.

## Revenue streams

1. **Resource Adequacy (RA):** a capacity payment for being available to the grid at set hours in each month, whether or not energy is sold. In practice this is contracted for 5–10+ years.
2. **Energy arbitrage:** buying power when it's cheap and selling it when it's expensive, while keeping enough charge to meet the RA obligation.
3. **Ancillary services (AS):** payment for holding capacity in reserve to keep the grid stable (Regulation Up/Down and Spin), awarded in hourly blocks.

## How it works

```mermaid
flowchart LR
    A["CAISO prices<br/>5-min energy, hourly AS<br/>Jul 2023 – Jun 2026"] --> B["code_v2.py<br/>48-hour optimisation<br/>every 5 minutes"]
    R["RA schedule and plant<br/>inputs from Excel"] --> B
    B --> C["Monthly revenue<br/>by stream"]
    C --> D["Revenue Forecast<br/>escalation, haircuts,<br/>scenario factors"]
    D --> E["Monthly Cash Flow<br/>opex, debt, tax, ITC,<br/>reserves"]
    E --> F["Outputs, Charts,<br/>Tax Equity, Checks"]
```

- **Dispatch (Python):** `code_v2.py` acts as the plant's Energy Management System (EMS). For every 5-minute step from Q3 2023 to Q2 2026 (315,048 steps), it solves a 48-hour optimisation to decide whether to charge, discharge or hold capacity for AS, while always meeting the RA commitment.
- **Few Python inputs on purpose:** the run takes 10–50 minutes depending on the machine, so it reads only a few inputs. Most commercial assumptions are applied in Excel as haircuts and adders, so they change instantly with no re-run.
- **Re-run check:** if an input that Python reads changes, the model warns the user and fails a check until the simulation is re-run. Python can be run and imported from buttons in the workbook without closing Excel.
- **Forecast:** revenue after June 2026 repeats the three-year cycle, with price escalation, a widening buy/sell spread and scenario factors applied on top.
- **Speed:** the three years are split into two-week chunks solved in parallel. A seam check makes the stitched result identical to one long sequential run. This cut run time from over 2 hours to about 10 minutes on a 24-core machine.

![Typical August day: dispatch, state of charge and price](docs/typical-day-august.png)

## Headline results

| Case | Project IRR | Equity IRR | Min DSCR (12-month trailing) | LLCR at COD |
|---|---|---|---|---|
| Base (management case) | 16.2% | 21.0% | 1.53x | 1.88x |
| Bank case (debt sized here) | 14.0% | 16.8% | 1.36x | 1.60x |
| Combined downside (covenant stress) | 9.1% | 8.8% | 0.90x | 1.11x |
| RA recontract low | 11.8% | 13.5% | 1.13x | 1.42x |
| Merchant at P90 | 15.3% | 19.6% | 1.46x | 1.79x |
| Capex overrun + delay | 14.0% | 17.4% | 1.40x | 1.67x |
| Performance / degradation | 15.8% | 20.3% | 1.52x | 1.88x |
| Upside | 23.0% | 35.9% | 1.99x | 2.42x |

All IRRs are after tax. Project IRR is unlevered; equity IRR is levered, before any tax equity split.

## Where to start

The **Cover Sheet** has the contents, the colour key and the headline results. After that, go **Outputs → Charts → Inputs → Scenarios**. The **Checks** tab shows 22 integrity checks (all must be OK; 21 in the versions without Python) and 9 commercial warnings.

## Pick a version

| Folder | What you get | Needs |
|---|---|---|
| [`excel-only/`](excel-only) | The full model as a plain `.xlsx`: every tab, results for the saved case | Excel only, no macros |
| [`excel-with-macros/`](excel-with-macros) | The same model with Load buttons to switch between the eight scenario cases | Excel with macros enabled |
| [`full/`](full) | Everything: the model, `code_v2.py` and the CAISO price data, so you can re-run the dispatch simulation from Excel | Windows, Excel with macros, Python 3.11+ (see [`full/README.md`](full/README.md)) |

All three hold the same model and give the same results. They differ only in what can be changed:

- **excel-only:** a fixed snapshot.
- **excel-with-macros:** can switch between the eight scenario cases.
- **full:** can also change dispatch inputs (plant size, RTE, the RA schedule) and re-run Python.

**Macros:** Windows blocks macros in downloaded files. Right-click the `.xlsm`, choose **Properties**, tick **Unblock**, then OK, and click **Enable Content** when Excel opens it.

## Assumptions and limitations

- **Perfect foresight within 48 hours:** the dispatch sees actual historic prices across its look-ahead window, so simulated revenue is an upper bound on what a real operator would earn. The model's haircuts are there to bring it down to a realistic level.
- **Price taker:** the battery doesn't move the market prices it trades against.
- **History repeats:** long-term revenue is built from the 2023–2026 price cycle with escalation, not from a fundamental price forecast.
- **Tax equity is simplified:** the investor is assumed large enough to use all tax benefits as they arise, and the tax equity case carries no senior debt.
- **Placeholder inputs:** some cost and commercial inputs are placeholders and are noted as such in the workbook. With real quotes and contracts they would be filled in the same way.

## About

Built by Evan Freitag as a self-directed project to learn project finance modelling and battery dispatch optimisation. Feedback is welcome: please open an issue.

**Version 1.0.8.** The workbook's **Change Log** tab lists changes from 1.0 onwards.
