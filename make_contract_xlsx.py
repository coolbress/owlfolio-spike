"""Builds the throwaway sheet for test 10, trade IDs and moving values between files. Values are invented.

contract.xlsx            one file that carries everything the ID and upgrade decisions lean on
contract-expected.json   what was written to Input!A5:K34, for app.js to compare with after the conversion

Run: uv run --with openpyxl python make_contract_xlsx.py .

Sheets (ASCII names; app.js reads fixed A1 addresses):

Input    row 4 headings, rows 5 to 34 thirty trades, rows 5 to 1004 styled.
         A date, B account, C type, D ticker (text), E currency, F quantity, G price, H fee, I rate, J memo,
         K trade ID (text), L amount (one array formula in L4, the heading row, spilling down),
         M the ID again in a HIDDEN column, N the ID again in a grouped column,
         O the original row order in a grouped and collapsed column.
         Fixed rows app.js knows: D5 "005930" as text, D6 "KRX:005930", K7 "421e24", K8 "00012345", K9 "12345678".
         Validation: C:C whole column (list, warning), E5:E1004 (list, reject), F5:F1004 (decimal, warning).
         Conditional format: A:A whole column, K5:K1004 (duplicate IDs).
Calc     protected sheet. B1 template_version, B2 schema_version, B3 migrated_to (empty), B4 banner formula on B3,
         B5 NOW(), B6 trade count, B7 ID count, B8 amount total, B9 rows whose ID appears more than once.
Hidden   a hidden sheet.
Notes    free text; app.js also uses Notes!A10 down as an unstyled scratch area.
"""

import json
import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(sys.argv[1])
OUT.mkdir(parents=True, exist_ok=True)

FIRST, N, STYLED_LAST = 5, 30, 1004
ALPHABET = "23456789ABCDEFGHJKMNPQRSTVWXYZ"
rnd = random.Random(11)


def new_id() -> str:
    return "t" + "".join(rnd.choice(ALPHABET) for _ in range(8))


def down(col: str, first: int = FIRST, sheet: str = "") -> str:
    # Open-ended range that xlsx can hold, as in make_spike_xlsx.py.
    return f"{sheet}${col}${first}:INDEX({sheet}${col}:${col},ROWS({sheet}${col}:${col}))"


TICKERS = ["NASDAQ:AAPL", "NASDAQ:NVDA", "000660", "KRX:000660", "NYSEARCA:SCHD", "KOSDAQ:247540"]
MEMOS = [None, "first buy", "1/2", "=1+1", "+82 10", "TRUE", "1,234", "2026-01-05", " leading space", "007",
         "1e5", "3월 4일", "50%", "$12", None, "메모", None]
QTYS = [0.123456789, 1.5, 10, 0.333333333333, 1234567.891, 3, 0.001, 25]
PRICES = [71200, 228.5, 1234567890123.45, 0.0001, 190000, 27.13, 9007199254740992]


def trades() -> list[list]:
    start = date(2024, 2, 29)
    out = []
    for i in range(N):
        day = start + timedelta(days=rnd.choice([0, 0, 37, 37, 120, 301, 455, 455, 600, 672, 800, 950, 1000]))
        ticker = "005930" if i == 0 else "KRX:005930" if i == 1 else rnd.choice(TICKERS)
        usd = ticker.startswith(("NASDAQ", "NYSE"))
        out.append([
            day, rnd.choice(["ISA", "Brokerage", "연금"]), rnd.choice(["BUY", "BUY", "SELL", "DIVIDEND"]), ticker,
            "USD" if usd else "KRW", QTYS[i % len(QTYS)], PRICES[i % len(PRICES)],
            None if i % 4 == 0 else round(rnd.uniform(0, 30), 2), 1391.25 + i if usd else None,
            MEMOS[i % len(MEMOS)],
            {2: "421e24", 3: "00012345", 4: "12345678"}.get(i) or new_id(),
        ])
    assert len({json.dumps(r[:10], default=str) for r in out}) == N, "A:J must tell every trade apart"
    assert len({r[10] for r in out}) == N
    return out


wb = Workbook()

# ------------------------------------------------------------ Input
inp = wb.active
inp.title = "Input"
inp["A1"] = "Trades (test 10). Invented values."
for j, h in enumerate(["Date", "Account", "Type", "Ticker", "Currency", "Qty", "Price", "Fee", "Rate", "Memo", "ID"]):
    inp.cell(4, 1 + j, h).font = Font(bold=True)
inp["M4"], inp["N4"], inp["O4"] = "ID (hidden column)", "ID (grouped column)", "Original order"
A, F, G = down("A", 4), down("F", 4), down("G", 4)
# One formula in the heading row that also writes its own heading, as the real template does.
inp["L4"] = f'=ARRAYFORMULA(IF(ROW({A})=4,"Amount",IF({A}="",,{F}*{G})))'
rows = trades()
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        if v is None:
            continue
        c = inp.cell(FIRST + i, 1 + j, v)
        if isinstance(v, str):
            c.data_type = "s"  # "=1+1" and "005930" stay text; openpyxl would make the first a formula
    for col in (13, 14):
        inp.cell(FIRST + i, col, r[10]).data_type = "s"
    inp.cell(FIRST + i, 15, i + 1)
gray = PatternFill("solid", fgColor="EEEEEE")
for row in range(FIRST, STYLED_LAST + 1):
    inp.cell(row, 1).number_format = "yyyy-mm-dd"
    inp.cell(row, 7).number_format = "#,##0.00"
    for col in (4, 11, 13, 14):
        inp.cell(row, col).number_format = "@"
    inp.cell(row, 11).fill = gray
inp.column_dimensions["A"].width = 12
inp.column_dimensions["K"].width = 11
inp.column_dimensions["M"].hidden = True
inp.column_dimensions["N"].outlineLevel = 1
inp.column_dimensions["O"].outlineLevel = 1
inp.column_dimensions["O"].hidden = True
inp.freeze_panes = "A5"

whole = DataValidation(type="list", formula1='"BUY,SELL,DIVIDEND"', allow_blank=True, errorStyle="warning")
whole.add("C1:C1048576")  # how a file stores the whole column C:C
fixed = DataValidation(type="list", formula1='"KRW,USD"', allow_blank=True, errorStyle="stop")
fixed.add(f"E{FIRST}:E{STYLED_LAST}")
number = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, errorStyle="warning")
number.add(f"F{FIRST}:F{STYLED_LAST}")
for dv in (whole, fixed, number):
    inp.add_data_validation(dv)
inp.conditional_formatting.add(
    "A1:A1048576", FormulaRule(formula=['AND($A1<>"",$C1="SELL")'], fill=PatternFill("solid", bgColor="FFE0B2")))
inp.conditional_formatting.add(
    f"K{FIRST}:K{STYLED_LAST}",
    FormulaRule(formula=[f"COUNTIF($K${FIRST}:$K${STYLED_LAST},$K{FIRST})>1"], fill=PatternFill("solid", bgColor="FFCDD2")))

# ------------------------------------------------------------ Calc
calc = wb.create_sheet("Calc")
K = f"Input!$K${FIRST}:$K${STYLED_LAST}"
for k, (label, value) in enumerate([
    ("template_version", 1),
    ("schema_version", 1),
    ("migrated_to", None),
    ("banner", '=IF(B3="","","This file was upgraded. Use the new file: "&B3)'),
    ("now", "=NOW()"),
    ("trade_count", f'=COUNTA({down("A", sheet="Input!")})'),
    ("id_count", f'=COUNTA({down("K", sheet="Input!")})'),
    ("amount_total", f'=SUM({down("L", sheet="Input!")})'),
    ("rows_with_a_repeated_id", f'=SUMPRODUCT(({K}<>"")*(COUNTIF({K},{K})>1))'),
], start=1):
    calc.cell(k, 1, label)
    if value is not None:
        calc.cell(k, 2, value)
calc.protection.sheet = True  # xlsx has no warning-only kind; what the conversion makes of this is the question

# ------------------------------------------------------------ Hidden, Notes
hid = wb.create_sheet("Hidden")
hid["A1"], hid["B1"] = "lookup", 42
hid.sheet_state = "hidden"
notes = wb.create_sheet("Notes")
notes["A1"] = "Free text the person keeps. 자유롭게 적는 메모."
notes["A2"] = "Second line, with a number 12345 and a date 2026-12-02 inside the sentence."
notes["A3"] = "Rows 10 and below are a scratch area for test 10."

for key, ref in {
    "owl_trades": f"Input!$A${FIRST}:$K${STYLED_LAST}",
    "owl_trade_ids": f"Input!$K${FIRST}:$K${STYLED_LAST}",
    "owl_trade_dates": f"Input!$A${FIRST}:$A${STYLED_LAST}",
    "owl_ids_whole_column": "Input!$K:$K",
    "template_version": "Calc!$B$1",
    "schema_version": "Calc!$B$2",
    "migrated_to": "Calc!$B$3",
    "owl_banner": "Calc!$B$4",
}.items():
    wb.defined_names[key] = DefinedName(key, attr_text=ref)

wb.save(OUT / "contract.xlsx")

EPOCH = date(1899, 12, 30)
expected = [[(v - EPOCH).days if isinstance(v, date) else "" if v is None else v for v in r] for r in rows]
(OUT / "contract-expected.json").write_text(
    json.dumps({"first": FIRST, "rows": expected}, ensure_ascii=False, indent=0) + "\n", encoding="utf-8")
print("ok contract.xlsx,", N, "trades, rows", FIRST, "to", FIRST + N - 1)
for i, r in enumerate(rows[:6]):
    print(f"  row {FIRST + i}: D={r[3]!r} K={r[10]!r}")
