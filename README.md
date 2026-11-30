# Toronto Condo Investment: 10-Year Financial Model & Market Research

A fully dynamic Excel model that evaluates a CAD 1,000,000 Toronto condo as a leveraged rental investment over a 10-year hold. It combines market research from major banks, CMHC and industry analysts with a formula-driven cash flow model, scenario analysis and sensitivity testing. The output is an investment verdict a decision-maker can act on.

![Dashboard](images/dashboard.png)

## The question

Should an investor buy a $1M Toronto condo with 20% down, a 6% 30-year mortgage and $4,000/month rent, and hold it for 10 years?

## Headline findings (Base case)

| Metric | Result |
|---|---|
| Levered IRR | **3.6%** (vs 7% hurdle) |
| NPV at 7% | **($88k)** |
| Year-1 cash flow | **($24.7k)**, about ($2,060)/month |
| Year-1 DSCR | **0.57x** |
| Cap rate vs mortgage rate | **3.24% vs 6.00%**, so leverage works against the investor |
| Appreciation needed to break even | **1.6%/yr** |
| Appreciation needed for the 7% hurdle | **4.2%/yr** (close to the 2011-2025 boom-era average of 4.8%) |

**Verdict: don't proceed on these terms.** The asset earns less than the debt costs, so the deal only works as a leveraged bet on appreciation, funded by ~$211k of cumulative negative cash flow.

### Scenarios

| Scenario | Appreciation Yr1 / Yr2 / Yr3-10 | 10-yr CAGR | IRR | Net profit |
|---|---|---|---|---|
| Bear | -7% / -4% / +1% | -0.3% | -8.9% | ($220k) |
| Base | -2% / +2.5% / +3.5% | 2.8% | 3.6% | $142k |
| Bull | 0% / +4% / +5% | 4.4% | 7.9% | $363k |

## How the appreciation assumptions were set

I didn't guess the appreciation rates. Each scenario is tied to published research (full source list on the Research tab):

* **History:** TRREB GTA condo average prices grew ~4.8%/yr from Q4-2011 to Q4-2025, but that period had falling rates and record immigration. Prices are ~21% below the Q1-2022 peak (nominal).
* **Forecasts:** TD expects a further 2-3% decline in 2027, then ~3%/yr from 2028. RBC and CMHC see condo weakness into 2027 with gradual recovery. CIBC and BMO expect no quick turnaround. CBRE sees a stronger market in 3-4 years once inventory clears.
* **Macro drivers:** Bank of Canada hiked to 2.50% (Oct 2026); the immigration plan caps temporary residents below 5% of population by end-2027; condo completions are falling sharply (Urbanation expects near-zero deliveries by 2029); rental vacancy peaked at 5.4% in Q1-2026 and rents now look to be bottoming.
* **Source report:** key figures were pulled from the [TRREB Condo Market Report Q4-2025](https://trreb.ca/market-data/condo-market-report/) (sales -15% y/y, average price -5.1%, average 3-bed rent $3,777).

## Sensitivity analysis

![Sensitivity](images/sensitivity.png)

The grid runs interest rates of 5% to 7% against appreciation from -2% to +5%. I extended the range below zero so the downside is visible. At 6%, any appreciation below about 1.6%/yr loses money in nominal terms. A separate table stress-tests the operating-cost ratio: a bottom-up Toronto cost stack (condo fees, property tax, insurance, repairs, leasing) runs ~47% of rental income, not the 25% in the brief, which cuts the Base IRR to ~0.7%.

## Workbook structure

| Tab | What it does |
|---|---|
| Dashboard | KPIs, live Bear/Base/Bull comparison, equity growth and cumulative cash flow charts |
| Exec_Summary | Verdict and key risks; headline numbers are live formulas |
| Research | Historical data, forecast comparison, macro drivers, scenario derivation, sources |
| Assumptions | Every input in one place (blue = editable), with a scenario drop-down |
| Model | 10-year annual model: rent, vacancy, EGI, opex, NOI, debt service, cash flow, equity build-up, exit, IRR, NPV, equity multiple. Formula logic is written next to each row |
| Amortization | 30-year annual schedule (principal/interest split, renewal reset) |
| Sensitivity | IRR, equity and net profit grids, plus opex stress test and Year-1 cash flow by rate |
| Scenario_Calc / Sens_Calc | Calculation engines behind the scenario comparison and sensitivity grids |

## Modelling details

* **Canadian mortgage maths:** semi-annual compounding (Interest Act), converted to an effective monthly rate, with a toggle for monthly compounding.
* **Renewal risk:** the rate can reset after the 5-year term; the payment is re-amortized on the remaining balance.
* **Acquisition costs:** Ontario LTT and Toronto MLTT calculated from tax brackets, plus an optional non-resident tax input.
* **Closed-form break-evens:** the exit value needed to hit the hurdle IRR is calculated directly, with no Goal Seek, so it updates live.
* **No hard-coded outputs:** every result is a formula; changing any input recalculates the whole workbook.
* **Checks:** an equity reconciliation row (down payment + principal paydown + appreciation = equity) and the base-case IRR verified against an independent Python calculation.

## Rebuilding the workbook

The workbook is generated with Python and openpyxl:

```bash
pip install openpyxl
python src/build_model.py
```

Open the output in Excel to calculate the formulas.

## Skills demonstrated

Financial modelling (DCF, IRR/NPV, leveraged returns, amortization), scenario and sensitivity analysis, market research and synthesis, data validation and reconciliation, Excel model design, and Python automation (openpyxl).

## Disclaimer

This is an analytical portfolio project, not financial advice. Returns are pre-tax, and the market data reflects sources available as of November 2026.

---
**Author:** Olamide Abioro, Data Analyst · MSc Data Analytics (First Class), National College of Ireland
