# Global Markets & Macro Dashboard

An Excel model tracking 10 UK and US macro/market indicators - policy rates,
inflation, unemployment, 10-year bond yields, and equity indices - built
with live formulas and charts, then read by Gemini to write the kind of
short markets commentary a research analyst would attach to a monthly data
pack.

## Why Excel, not another Python/Streamlit project

My other 4 projects are all Python. Excel is on my CV too, but none of them
actually showed it - and Excel is still the tool most finance teams actually
work in day to day, especially for exactly this kind of monthly indicator
tracking. So here the *analysis itself* lives in Excel - real formulas, not
values pasted in from Python - and GenAI's role is deliberately narrow: read
the workbook's own computed numbers and write the commentary, the same way
the other projects use it to explain a result rather than produce one from
nothing.

## Data sources

10 series, free and public, no API keys:

| Indicator | UK | US |
|---|---|---|
| Policy interest rate | [Bank of England database](https://www.bankofengland.co.uk/boeapps/database/) (Bank Rate) | [FRED](https://fred.stlouisfed.org/) (Fed Funds Rate) |
| CPI inflation (YoY) | [ONS](https://www.ons.gov.uk/economy/inflationandpriceindices) (CPI annual rate) | FRED (CPI index, converted to YoY % here) |
| Unemployment rate | ONS | FRED |
| 10-year government bond yield | FRED (UK gilt yield series) | FRED (10Y Treasury) |
| Equity index | [Yahoo Finance](https://finance.yahoo.com/) (FTSE 100) | Yahoo Finance (S&P 500) |

Monthly, January 2016 to present (128 months) - long enough to cover a full
rate-hiking cycle, short enough that every series actually has full
coverage (some, like the FRED S&P 500 series, only start in 2016).

## Pipeline

```mermaid
flowchart LR
    A["10 series pulled\nBoE, ONS, FRED,\nYahoo Finance"] -->|pull_data.py| B["data/macro_data_monthly.csv"]
    B -->|build_workbook.py| C["Excel: Data + Summary\n+ Charts sheets, live formulas"]
    C -->|recalc_excel.py| D["Formulas calculated,\nchecked for errors"]
    D -->|generate_commentary.py| E["Gemini reads Summary,\nwrites Commentary sheet"]
```

![How the dashboard works](outputs/pipeline_diagram.png)

## The Excel model

`analysis/Global_Markets_Macro_Dashboard.xlsx` has four sheets:

1. **Data** - the 128 raw monthly rows (blue = pulled input values), plus 4
   formula columns: UK and US **real policy rate** (nominal rate minus CPI
   inflation - a standard, simplified proxy for whether monetary policy is
   actually tight or loose once inflation is accounted for), and both
   equity indices **rebased to 100** at Jan 2016 so FTSE (~6,000) and S&P
   500 (~1,900) are actually comparable on the same chart.
2. **Summary** - one row per indicator: latest, 12-month change, period
   min/max/average - every cell a formula referencing Data, not a value
   computed in Python. "Latest" specifically means the most recent
   *published* reading, not just whatever's in the last row - some series
   (UK unemployment especially) lag others by a month or more, so a naive
   "last row" formula would show a wrong 0 for anything not yet published.
   See the comment in `src/build_workbook.py` for the actual formula.
3. **Charts** - 5 UK vs US line charts, built from the Data sheet directly.
4. **Commentary** - Gemini's write-up of the Summary sheet's own numbers.

## Results

![UK vs US policy interest rate, 2016-2026](outputs/chart_policy_rate.png)

Both central banks cut rates to near-zero through the pandemic, then hiked
sharply through 2022-2023 as inflation spiked, and have been cutting again
since - the US Fed Funds Rate peaked slightly above the UK Bank Rate (5.33%
vs 5.25%) and both now sit close together (3.63% vs 3.75%).

![UK FTSE 100 vs US S&P 500, rebased to 100 at Jan 2016](outputs/chart_equity_rebased.png)

**The clearest finding in the whole dataset**: £100 invested in the S&P 500
in Jan 2016 would be worth ~£401 today; the same £100 in the FTSE 100 would
be worth ~£177. The US market has returned roughly **4x** what the UK market
has over the same 10 years - a gap that's easy to miss when looking at the
two indices' raw point levels (FTSE ~10,700, S&P ~7,800) rather than their
actual growth.

| Indicator | Latest | 12-Month Change | Period Range |
|---|---|---|---|
| UK Bank Rate | 3.75% | -0.25pp | 0.10% - 5.25% |
| US Fed Funds Rate | 3.63% | -0.70pp | 0.05% - 5.33% |
| UK CPI Inflation (YoY) | 2.60% | -1.00pp | 0.20% - 11.10% |
| US CPI Inflation (YoY) | 3.30% | +0.56pp | 0.20% - 8.98% |
| UK Real Policy Rate | 1.15% | +0.50pp | -8.85% - 3.30% |
| US Real Policy Rate | 0.33% | -1.26pp | -8.37% - 2.72% |

Full table, all 10 indicators: `analysis/Global_Markets_Macro_Dashboard.xlsx`
(Summary sheet).

## GenAI commentary

`generate_commentary.py` sends the Summary sheet's own computed values (not
the raw data - the point is to comment on the same numbers a reader of the
workbook would see) to Gemini and asks for a short, research-note-style
write-up: the overall picture, what the real policy rate implies about how
tight monetary policy actually is in each country, a genuine observation on
the bond/equity data, and an explicit caveat about what monthly, lagged
macro data can't tell you. Written into the workbook's own Commentary sheet,
not left as a separate file - see `results/market_commentary.md` for the
same text.

## Reproducing this project

**1. Clone the repo**

```bash
git clone https://github.com/sarayurkotha/global-markets-macro-dashboard.git
cd global-markets-macro-dashboard
```

**2. Install the dependencies**

```bash
python -m venv venv
venv\Scripts\activate        # Windows - on macOS/Linux use: source venv/bin/activate
pip install -r requirements.txt
```

**3. Get a free API key** at [aistudio.google.com](https://aistudio.google.com)
(Google account, no credit card, ~2 minutes) - only needed for
`generate_commentary.py`, not the data/Excel steps.

**4. Set up your `.env` file**

```bash
cp .env.example .env
```

Then open `.env` and replace `your-key-here` with your key.

**5. Run the scripts in order**, from inside `src/`:

```bash
cd src
python pull_data.py             # -> data/macro_data_monthly.csv (10 series, no API key needed)
python build_workbook.py        # -> analysis/Global_Markets_Macro_Dashboard.xlsx
python recalc_excel.py ../analysis/Global_Markets_Macro_Dashboard.xlsx   # calculates formulas, checks for errors
python generate_commentary.py   # -> Commentary sheet + results/market_commentary.md (1 API call)
python recalc_excel.py ../analysis/Global_Markets_Macro_Dashboard.xlsx   # re-run - see note below
python build_explainer_diagram.py  # -> outputs/pipeline_diagram.png (no API calls)
```

**Note on `recalc_excel.py` running twice**: `generate_commentary.py` opens
and re-saves the workbook (to add the Commentary sheet) using `openpyxl`,
which strips cached formula values on save - this is a documented `openpyxl`
behaviour, not a bug. Running `recalc_excel.py` again afterwards restores
them. Re-running `build_workbook.py` rebuilds the Data/Summary/Charts sheets
from scratch and will remove the Commentary sheet - re-run
`generate_commentary.py` after if you do.

`recalc_excel.py` uses actual Microsoft Excel via COM automation (Windows
only) rather than LibreOffice, since `openpyxl` never calculates formulas
itself - see the comments in that file.

## Repository structure

```
README.md
ARTICLE.md
requirements.txt
LICENSE
.env                              (gitignored - you create this yourself)
.env.example                      (checked in - shows the required variable name)
data/
  macro_data_monthly.csv
src/
  pull_data.py
  build_workbook.py
  recalc_excel.py
  generate_commentary.py
  build_explainer_diagram.py
analysis/
  Global_Markets_Macro_Dashboard.xlsx
results/
  market_commentary.md
outputs/
  pipeline_diagram.png
  chart_policy_rate.png
  chart_equity_rebased.png
```
