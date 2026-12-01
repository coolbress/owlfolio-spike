"""Builds the throwaway spike sheets. Values are invented.

spike.xlsx       a tiny sheet: input rows, a live quote, a historical-quote cell, named ranges
perf-row.xlsx    2,000 trades, running sums in row order (the old design)
perf-date.xlsx   2,000 trades, running sums in (date, row) order (the proposed design)
"""

import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

OUT = Path(sys.argv[1])
OUT.mkdir(parents=True, exist_ok=True)


def name(wb: Workbook, key: str, ref: str) -> None:
    wb.defined_names[key] = DefinedName(key, attr_text=ref)


def down(col: str, first: int = 5, sheet: str = "") -> str:
    # The sheet name goes on both halves; without it INDEX points at the formula's own sheet.
    return f"{sheet}${col}${first}:INDEX({sheet}${col}:${col},ROWS({sheet}${col}:${col}))"


# ---------------------------------------------------------------- spike.xlsx
wb = Workbook()
inp = wb.active
inp.title = "Input"
inp["A4"], inp["B4"], inp["C4"], inp["D4"], inp["E4"] = "Date", "Type", "Ticker", "Qty", "Price"
rows = [(date(2026, 1, 5), "BUY", "NASDAQ:AAPL", 10, 228.5), (date(2026, 2, 3), "BUY", "NASDAQ:MSFT", 3, 410)]
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        inp.cell(5 + i, 1 + j, v)
calc = wb.create_sheet("Contract")
calc["A1"], calc["B1"] = "version", 1
calc["A2"], calc["B2"] = "live_price_aapl", '=GOOGLEFINANCE("NASDAQ:AAPL","price")'
calc["A3"], calc["B3"] = "close_30d_ago_aapl", (
    '=IFERROR(INDEX(GOOGLEFINANCE("NASDAQ:AAPL","close",TODAY()-40,TODAY()-30),2,2),"no value")')
calc["A4"], calc["B4"] = "return_30d_aapl", "=IFERROR(B2/B3-1,\"no value\")"
calc["A5"], calc["B5"] = "trade_count", f'=COUNTA({down("A", sheet="Input!")})'
calc["A6"], calc["B6"] = "total_qty", f"=SUM({down("D", sheet="Input!")})"
calc["A7"], calc["B7"] = "market_value_usd", (
    f'=SUM(ARRAYFORMULA(IFERROR({down("D", sheet="Input!")}*'
    f'IF({down("C", sheet="Input!")}="NASDAQ:AAPL",B2,0),0)))')
calc["A8"], calc["B8"] = "today", "=TODAY()"
calc["A9"], calc["B9"] = "now", "=NOW()"
for k in range(1, 10):
    name(wb, f"owl_{calc[f'A{k}'].value}", f"Contract!$B${k}")
name(wb, "owl_input_dates", "Input!$A$5:$A$2000")
wb.save(OUT / "spike.xlsx")


# ---------------------------------------------------------------- perf-*.xlsx
def perf(order: str) -> None:
    rnd = random.Random(7)
    tickers = [f"NASDAQ:T{i:02d}" for i in range(40)]
    wb = Workbook()
    inp = wb.active
    inp.title = "Input"
    for j, h in enumerate(["Date", "Type", "Ticker", "Qty", "Price"]):
        inp.cell(4, 1 + j, h)
    start = date(2020, 1, 1)
    days = sorted(rnd.randrange(0, 2400) for _ in range(2000))
    if order == "date":
        rnd.shuffle(days)  # proposed design: any order must still compute
    for i, d in enumerate(days):
        sell = i > 50 and rnd.random() < 0.25
        inp.cell(5 + i, 1, start + timedelta(days=d))
        inp.cell(5 + i, 2, "SELL" if sell else "BUY")
        inp.cell(5 + i, 3, rnd.choice(tickers))
        inp.cell(5 + i, 4, rnd.randint(1, 5))
        inp.cell(5 + i, 5, round(rnd.uniform(10, 500), 2))
    t = wb.create_sheet("Calc")
    A, B, C, D, E = (down(x, sheet="Input!") for x in "ABCDE")
    act = f'({A}<>"")'
    t["A5"] = f"=ARRAYFORMULA(IF({act},ROW({A}),))"
    t["B5"] = (f"=ARRAYFORMULA(IF({act},{A}*100000+ROW({A}),))" if order == "date"
               else f"=ARRAYFORMULA(IF({act},ROW({A}),))")
    key = down("B")
    t["C5"] = f'=ARRAYFORMULA(IF({act},IF({B}="SELL",-{D},{D}),))'          # qty change
    t["D5"] = f'=ARRAYFORMULA(IF({act},IF({B}="BUY",{D}*{E},0),))'          # cost added
    t["E5"] = f'=ARRAYFORMULA(IF({act},IF({B}="SELL",{D}*{E},0),))'         # proceeds
    # Six running sums per ticker, as the real core sheet has (quantity, cost, logs, epochs ...)
    for col, what in zip("FGHIJK", "CDECDE", strict=True):
        t[f"{col}5"] = (
            f'=MAP({C},{key},LAMBDA(k,s,IF(k="",0,SUMIFS({down(what)},{C},k,{key},"<="&s))))')
    # Both sheets get the same height, so whole-column ranges on each line up in SUMIFS.
    inp.cell(2100, 13, "end")
    t.cell(2100, 13, "end")
    t["M1"] = "total"
    t["M2"] = f"=SUM({down('F')})+SUM({down('G')})+COUNTA({A})"
    name(wb, "owl_perf_total", "Calc!$M$2")
    wb.save(OUT / f"perf-{order}.xlsx")


perf("row")
perf("date")
print("ok", sorted(p.name for p in OUT.iterdir()))
