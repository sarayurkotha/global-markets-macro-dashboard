"""
Builds the Excel model from data/macro_data_monthly.csv - two sheets:

    Data      the 128 months of pulled data, plus 4 formula columns
              (real policy rate = nominal rate minus inflation; equity
              indices rebased to 100 at the start of the window so FTSE
              and S&P are actually comparable)
    Summary   one row per indicator - latest reading, 12-month change,
              and the period min/max/average - every cell a formula
              referencing Data, not a value computed in Python

Charts (UK vs US: policy rate, inflation, unemployment, bond yields,
rebased equities) are added to their own Charts sheet.

Run recalc_excel.py afterwards to cache formula results - see README.
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
ANALYSIS_DIR = Path(__file__).resolve().parent.parent / "analysis"
OUT_PATH = ANALYSIS_DIR / "Global_Markets_Macro_Dashboard.xlsx"

TEAL = "087C7F"
TEAL_DARK = "05363D"
INPUT_BLUE = "0000FF"
HEADER_FILL = PatternFill(start_color=TEAL_DARK, end_color=TEAL_DARK, fill_type="solid")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
BODY_FONT = Font(name="Calibri", size=10)
INPUT_FONT = Font(name="Calibri", size=10, color=INPUT_BLUE)

DATA_COLUMNS = [
    ("Date", "Date", "yyyy-mm"),
    ("UK_Bank_Rate_Pct", "UK Bank Rate (%)", "0.00"),
    ("UK_CPI_Inflation_YoY_Pct", "UK CPI Inflation YoY (%)", "0.0"),
    ("UK_Unemployment_Rate_Pct", "UK Unemployment (%)", "0.0"),
    ("UK_10Y_Gilt_Yield_Pct", "UK 10Y Gilt Yield (%)", "0.00"),
    ("UK_FTSE100_Close", "UK FTSE 100 (Close)", "#,##0"),
    ("US_Fed_Funds_Rate_Pct", "US Fed Funds Rate (%)", "0.00"),
    ("US_CPI_Inflation_YoY_Pct", "US CPI Inflation YoY (%)", "0.0"),
    ("US_Unemployment_Rate_Pct", "US Unemployment (%)", "0.0"),
    ("US_10Y_Treasury_Yield_Pct", "US 10Y Treasury Yield (%)", "0.00"),
    ("US_SP500_Close", "US S&P 500 (Close)", "#,##0"),
]

# Formula columns, added after the 11 raw-data columns (source data
# ends at column K). Each is a real formula referencing the raw columns,
# not a value pre-computed in Python. Guarded with IF(OR(...="",...))
# because blank cells are treated as 0 in Excel arithmetic - without the
# guard, a blank input (a not-yet-published month) would silently produce
# a wrong computed 0 instead of a genuinely blank result.
FORMULA_COLUMNS = [
    ("UK Real Policy Rate (%)", lambda r: f'=IF(OR(B{r}="",C{r}=""),"",B{r}-C{r})', "0.00"),
    ("US Real Policy Rate (%)", lambda r: f'=IF(OR(G{r}="",H{r}=""),"",G{r}-H{r})', "0.00"),
    ("UK FTSE 100 (Rebased=100)", lambda r: f'=IF(F{r}="","",F{r}/F$2*100)', "0.0"),
    ("US S&P 500 (Rebased=100)", lambda r: f'=IF(K{r}="","",K{r}/K$2*100)', "0.0"),
]

SUMMARY_ROWS = [
    ("UK Bank Rate (%)", "B"), ("UK CPI Inflation YoY (%)", "C"),
    ("UK Unemployment (%)", "D"), ("UK 10Y Gilt Yield (%)", "E"),
    ("UK Real Policy Rate (%)", "L"),
    ("US Fed Funds Rate (%)", "G"), ("US CPI Inflation YoY (%)", "H"),
    ("US Unemployment (%)", "I"), ("US 10Y Treasury Yield (%)", "J"),
    ("US Real Policy Rate (%)", "M"),
]


def style_header(ws, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")


def build_data_sheet(wb: Workbook, df: pd.DataFrame) -> int:
    ws = wb.active
    ws.title = "Data"

    for col_idx, (_, label, _) in enumerate(DATA_COLUMNS, start=1):
        ws.cell(row=1, column=col_idx, value=label)
    for col_idx, (label, _, _) in enumerate(FORMULA_COLUMNS, start=len(DATA_COLUMNS) + 1):
        ws.cell(row=1, column=col_idx, value=label)
    style_header(ws, len(DATA_COLUMNS) + len(FORMULA_COLUMNS))

    n_rows = len(df)
    for i, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, (field, _, number_format) in enumerate(DATA_COLUMNS, start=1):
            value = getattr(row, field)
            cell = ws.cell(row=i, column=col_idx)
            if field == "Date":
                cell.value = pd.Timestamp(value).to_pydatetime()
            elif pd.notna(value):
                cell.value = float(value)
            cell.font = INPUT_FONT if field != "Date" else BODY_FONT
            cell.number_format = number_format

        for f_idx, (_, formula_fn, number_format) in enumerate(FORMULA_COLUMNS, start=len(DATA_COLUMNS) + 1):
            cell = ws.cell(row=i, column=f_idx, value=formula_fn(i))
            cell.font = BODY_FONT
            cell.number_format = number_format

    ws.freeze_panes = "B2"
    for col_idx in range(1, len(DATA_COLUMNS) + len(FORMULA_COLUMNS) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 16

    ws.cell(row=n_rows + 3, column=1,
             value="Sources: Bank of England database (Bank Rate); ONS (CPI, unemployment); "
                   "FRED, Federal Reserve Bank of St. Louis (US rates/CPI/unemployment, UK 10Y "
                   "gilt yield); Yahoo Finance (FTSE 100, S&P 500). Pulled by src/pull_data.py.").font = Font(
        name="Calibri", size=8, italic=True, color="5A6C70")
    ws.cell(row=n_rows + 4, column=1,
             value="Real policy rate = nominal policy rate minus CPI inflation (both %, columns "
                   "L-M) - a standard, simplified proxy for whether monetary policy is actually "
                   "tight or loose once inflation is accounted for.").font = Font(
        name="Calibri", size=8, italic=True, color="5A6C70")

    return n_rows


def build_summary_sheet(wb: Workbook, n_rows: int) -> None:
    ws = wb.create_sheet("Summary")
    headers = ["Indicator", "Latest", "12-Month Change", "Period Min", "Period Max", "Period Average"]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=h)
    style_header(ws, len(headers))

    last_data_row = n_rows + 1  # +1 for the header row in Data

    for i, (label, col) in enumerate(SUMMARY_ROWS, start=2):
        ws.cell(row=i, column=1, value=label).font = BODY_FONT
        # "Latest" means the most recent PUBLISHED reading, not whatever is
        # in the sheet's last row - some series (e.g. UK unemployment) lag
        # others by a month or more, so the last row is blank for them while
        # populated for others. LOOKUP(2,1/(range<>""),...) is the standard
        # Excel idiom for "last non-blank in a range"; used once for the
        # value itself and once (via ROW()) for its row number, so the
        # 12-month comparison lines up with that same column's own latest
        # real reading rather than an arbitrary fixed offset.
        col_range = f"Data!{col}$2:{col}${last_data_row}"
        row_range = f"ROW(Data!{col}$2:{col}${last_data_row})"
        latest_val = f'LOOKUP(2,1/({col_range}<>""),{col_range})'
        latest_row = f'LOOKUP(2,1/({col_range}<>""),{row_range})'
        latest = f"={latest_val}"
        change_12m = f"={latest_val}-INDEX(Data!{col}:{col},{latest_row}-12)"
        min_f = f"=MIN(Data!{col}2:{col}{last_data_row})"
        max_f = f"=MAX(Data!{col}2:{col}{last_data_row})"
        avg_f = f"=AVERAGE(Data!{col}2:{col}{last_data_row})"
        for col_idx, formula in enumerate([latest, change_12m, min_f, max_f, avg_f], start=2):
            cell = ws.cell(row=i, column=col_idx, value=formula)
            cell.font = BODY_FONT
            cell.number_format = "0.00"

    for col_idx in range(1, 7):
        ws.column_dimensions[get_column_letter(col_idx)].width = 20
    ws.column_dimensions["A"].width = 26

    ws.cell(row=len(SUMMARY_ROWS) + 3, column=1,
             value="Every cell above is a formula referencing the Data sheet, not a pasted "
                   "value - re-running pull_data.py with more recent months and re-pasting the "
                   "data will update this table automatically.").font = Font(
        name="Calibri", size=8, italic=True, color="5A6C70")


def _add_line_chart(ws, title: str, y_axis_title: str, data_cols: list, n_rows: int, anchor: str) -> None:
    chart = LineChart()
    chart.title = title
    chart.y_axis.title = y_axis_title
    chart.x_axis.title = "Month"
    chart.width, chart.height = 24, 10
    chart.style = 2

    # openpyxl's LineChart defaults BOTH axes to delete=True (hidden) -
    # without this, the chart renders with no axis numbers at all.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.number_format = "mmm yyyy"
    chart.x_axis.majorTickMark = "out"
    chart.y_axis.majorTickMark = "out"
    # 128 monthly points would make every-month tick labels unreadable -
    # show roughly one label per year instead.
    chart.x_axis.tickLblSkip = 12

    data_ws = ws.parent["Data"]
    cats = Reference(data_ws, min_col=1, min_row=2, max_row=n_rows + 1)
    for col_letter, _ in data_cols:
        col_idx = ord(col_letter) - ord("A") + 1
        data_ref = Reference(data_ws, min_col=col_idx, min_row=1, max_row=n_rows + 1)
        chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    for series in chart.series:
        series.smooth = False

    ws.add_chart(chart, anchor)


def build_charts_sheet(wb: Workbook, n_rows: int) -> None:
    ws = wb.create_sheet("Charts")
    ws.cell(row=1, column=1, value="UK vs US - Global Markets & Macro Dashboard").font = Font(
        name="Calibri", bold=True, size=14, color=TEAL_DARK)

    _add_line_chart(ws, "Policy Interest Rate (%)", "%",
                     [("B", "UK Bank Rate"), ("G", "US Fed Funds Rate")], n_rows, "A3")
    _add_line_chart(ws, "CPI Inflation, Year-on-Year (%)", "%",
                     [("C", "UK CPI YoY"), ("H", "US CPI YoY")], n_rows, "A23")
    _add_line_chart(ws, "Unemployment Rate (%)", "%",
                     [("D", "UK Unemployment"), ("I", "US Unemployment")], n_rows, "A43")
    _add_line_chart(ws, "10-Year Government Bond Yield (%)", "%",
                     [("E", "UK 10Y Gilt"), ("J", "US 10Y Treasury")], n_rows, "A63")
    _add_line_chart(ws, "Equity Index, Rebased to 100 at Jan 2016", "Index (Jan 2016 = 100)",
                     [("N", "FTSE 100 (rebased)"), ("O", "S&P 500 (rebased)")], n_rows, "A83")


def main() -> None:
    df = pd.read_csv(DATA_DIR / "macro_data_monthly.csv")
    wb = Workbook()
    n_rows = build_data_sheet(wb, df)
    build_summary_sheet(wb, n_rows)
    build_charts_sheet(wb, n_rows)

    ANALYSIS_DIR.mkdir(exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH} ({n_rows} data rows, Summary + Charts sheets)")


if __name__ == "__main__":
    main()
