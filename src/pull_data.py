"""
Pulls 10 macro/market series for the UK and US, aligns them to a common
monthly date range, and saves one clean CSV that build_workbook.py turns
into the Excel model. Every series comes from a free, no-API-key source:

    UK Bank Rate         Bank of England database (IUDBEDR)
    UK CPI inflation     ONS (D7G7, CPI annual rate, all items)
    UK unemployment      ONS (MGSX, aged 16+, seasonally adjusted)
    UK 10-year gilt      FRED (IRLTLT01GBM156N - OECD long-term rate, UK)
    UK equities          Yahoo Finance, FTSE 100 (^FTSE)
    US Fed funds rate    FRED (FEDFUNDS)
    US CPI inflation     FRED (CPIAUCSL, index - converted to YoY % here)
    US unemployment      FRED (UNRATE)
    US 10-year Treasury  FRED (DGS10)
    US equities          Yahoo Finance, S&P 500 (^GSPC)

Covers the last 10 years - long enough to see a full rate-hiking cycle,
short enough that all 10 series actually have full coverage (some FRED
series, e.g. SP500, only go back to 2016).
"""

import re
from io import StringIO
from pathlib import Path

import pandas as pd
import requests
import yfinance as yf

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
START_DATE = "2016-01-01"

# ONS and the Bank of England both reject requests with no/unrecognised
# User-Agent header (403) - a plain browser-style UA is enough to pass.
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}

FRED_SERIES = {
    "US_Fed_Funds_Rate": "FEDFUNDS",
    "US_CPI_Index": "CPIAUCSL",
    "US_Unemployment_Rate": "UNRATE",
    "US_10Y_Treasury_Yield": "DGS10",
    "UK_10Y_Gilt_Yield": "IRLTLT01GBM156N",
}


def fetch_fred(series_id: str) -> pd.Series:
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
    resp = requests.get(url, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    df = pd.read_csv(StringIO(resp.text), parse_dates=["observation_date"])
    df = df.set_index("observation_date")[series_id]
    return pd.to_numeric(df, errors="coerce")


MONTHLY_ROW = re.compile(r'^"(\d{4}) ([A-Z]{3})","(-?[\d.]+)"$')


def _fetch_ons_series(url: str) -> pd.Series:
    """
    ONS CSVs mix annual, quarterly, and monthly rows in one column with no
    label distinguishing them - only the text format does ("1989" vs
    "1989 Q1" vs "1989 JAN"). Regex-match the monthly rows directly rather
    than relying on row position, since the number of metadata/annual rows
    varies by series.
    """
    resp = requests.get(url, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    rows = []
    for line in resp.text.splitlines():
        m = MONTHLY_ROW.match(line.strip())
        if m:
            year, mon, value = m.groups()
            rows.append((f"{year} {mon}", float(value)))
    df = pd.DataFrame(rows, columns=["period", "value"])
    df["date"] = pd.to_datetime(df["period"], format="%Y %b")
    return df.set_index("date")["value"]


def fetch_ons(cdid: str, dataset: str) -> pd.Series:
    url = f"https://www.ons.gov.uk/generator?uri=/economy/inflationandpriceindices/timeseries/{cdid.lower()}/{dataset.lower()}&format=csv"
    return _fetch_ons_series(url)


def fetch_ons_unemployment() -> pd.Series:
    url = "https://www.ons.gov.uk/generator?uri=/employmentandlabourmarket/peoplenotinwork/unemployment/timeseries/mgsx/lms&format=csv"
    return _fetch_ons_series(url)


def fetch_boe_bank_rate() -> pd.Series:
    url = (
        "https://www.bankofengland.co.uk/boeapps/database/_iadb-fromshowcolumns.asp"
        "?csv.x=yes&Datefrom=01/Jan/2016&Dateto=now&SeriesCodes=IUDBEDR"
        "&CSVF=TN&UsingCodes=Y&VPD=Y&VFD=N"
    )
    resp = requests.get(url, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    df = pd.read_csv(StringIO(resp.text))
    df.columns = ["date", "value"]
    df["date"] = pd.to_datetime(df["date"], format="%d %b %Y")
    return df.set_index("date")["value"].astype(float)


def fetch_equity_index(ticker: str) -> pd.Series:
    df = yf.download(ticker, start=START_DATE, progress=False)
    return df["Close"][ticker]


def to_monthly_last(series: pd.Series) -> pd.Series:
    return series.resample("MS").last() if not isinstance(series.index, pd.PeriodIndex) else series


def main() -> None:
    print("Fetching UK Bank Rate (Bank of England)...")
    uk_rate = to_monthly_last(fetch_boe_bank_rate().resample("D").ffill())

    print("Fetching UK CPI inflation (ONS)...")
    uk_cpi = fetch_ons("d7g7", "mm23")

    print("Fetching UK unemployment (ONS)...")
    uk_unemployment = fetch_ons_unemployment()

    print("Fetching FRED series (US rates/inflation/unemployment, UK gilt yield)...")
    fred_data = {name: to_monthly_last(fetch_fred(series_id).resample("D").ffill())
                 for name, series_id in FRED_SERIES.items()}

    print("Fetching FTSE 100 and S&P 500 (Yahoo Finance)...")
    ftse = to_monthly_last(fetch_equity_index("^FTSE"))
    spx = to_monthly_last(fetch_equity_index("^GSPC"))

    # US CPI is an index level (e.g. 310.3), not a rate - convert to a
    # year-on-year % change so it's comparable to the UK's CPI annual rate.
    us_cpi_yoy = fred_data["US_CPI_Index"].pct_change(periods=12, fill_method=None) * 100

    combined = pd.DataFrame({
        "UK_Bank_Rate_Pct": uk_rate,
        "UK_CPI_Inflation_YoY_Pct": uk_cpi,
        "UK_Unemployment_Rate_Pct": uk_unemployment,
        "UK_10Y_Gilt_Yield_Pct": fred_data["UK_10Y_Gilt_Yield"],
        "UK_FTSE100_Close": ftse,
        "US_Fed_Funds_Rate_Pct": fred_data["US_Fed_Funds_Rate"],
        "US_CPI_Inflation_YoY_Pct": us_cpi_yoy,
        "US_Unemployment_Rate_Pct": fred_data["US_Unemployment_Rate"],
        "US_10Y_Treasury_Yield_Pct": fred_data["US_10Y_Treasury_Yield"],
        "US_SP500_Close": spx,
    })

    combined = combined.loc[START_DATE:].dropna(how="all")
    combined.index.name = "Date"

    DATA_DIR.mkdir(exist_ok=True)
    out_path = DATA_DIR / "macro_data_monthly.csv"
    combined.to_csv(out_path)
    print(f"\nSaved {len(combined)} monthly rows ({combined.index.min().date()} to "
          f"{combined.index.max().date()}) to {out_path}")
    print(f"Missing values per column:\n{combined.isna().sum()}")


if __name__ == "__main__":
    main()
