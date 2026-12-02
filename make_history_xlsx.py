"""Builds the throwaway sheets for test 7, computed history. Values are invented.

history-daily.xlsx    total assets for each of 730 days, from the trades and GOOGLEFINANCE history
history-weekly.xlsx   the same for 105 Fridays, with WEEKLY history

Run: uv run --with openpyxl python make_history_xlsx.py .

Sheets (ASCII names, because named ranges did not survive the conversion in earlier runs and
app.js reads fixed A1 addresses instead):

Trades   A date, B BUY/SELL, C ticker, D quantity, E price, F signed quantity; rows 5 to 400
Prices   one GOOGLEFINANCE history call per ticker in row 2, three columns apart (date, close);
         the header lands in row 2 and the data from row 3. The last block is CURRENCY:USDKRW.
History  rows 5 on: A date, B:K quantity held, L:U last close on or before the date, V USDKRW,
         W total in KRW without the invalid ticker, X total with it
Probe    A label, B value, C kind (num, date or info), D note. B2:B9 is the summary the page polls;
         the rest is one sub-question per row. PROBE_ROWS printed at the end lists every address.

Formula text follows make_spike_xlsx.py: Google-only functions (GOOGLEFINANCE, ARRAYFORMULA, MAP,
BYROW, LAMBDA) are written as plain text with no _xlfn prefix, which is what converted before.
"""

import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter as col

OUT = Path(sys.argv[1])
OUT.mkdir(parents=True, exist_ok=True)

# (ticker, priced in USD, a rough price for the invented trades)
TICKERS = [
    ("NASDAQ:AAPL", True, 230), ("NASDAQ:NVDA", True, 140), ("NASDAQ:QQQ", True, 520),
    ("NYSEARCA:SCHD", True, 27), ("NASDAQ:GOOGL", True, 180), ("NASDAQ:MSFT", True, 430),
    ("KRX:005930", False, 60000), ("KRX:000660", False, 190000), ("KOSDAQ:247540", False, 130000),
    ("NASDAQ:ZZZZQX", True, 10),  # deliberately invalid: what does one #N/A do to the total
]
INVALID = len(TICKERS) - 1
FX = "CURRENCY:USDKRW"
END = date(2026, 11, 30)          # a fixed last day, so the files are the same on every build
FETCH_FROM = date(2024, 11, 16)   # a Saturday two weeks before the first day; first row hoped: Mon 11-18
FETCH_TO = END + timedelta(days=1)
TRADE_LAST, PRICE_LAST = 400, 900  # last row of the trade and price ranges


def d(x: date) -> str:
    return f"DATE({x.year},{x.month},{x.day})"


def gf(ticker: str, start: date, end: date | None = None, step: str = "DAILY") -> str:
    attr = "price" if ticker.startswith("CURRENCY:") else "close"
    if end is None:
        return f'GOOGLEFINANCE("{ticker}","{attr}",{d(start)})'
    return f'GOOGLEFINANCE("{ticker}","{attr}",{d(start)},{d(end)},"{step}")'


def block(i: int, which: int = 0) -> str:
    """The date (0) or close (1) column of ticker i on the Prices sheet, rows 3 down."""
    c = col(1 + 3 * i + which)
    return f"Prices!${c}$3:${c}${PRICE_LAST}"


def trades() -> list[tuple[date, str, str, int, float]]:
    rnd = random.Random(7)
    held = [0] * len(TICKERS)
    out = []
    for off in sorted(rnd.randrange(1, 720) for _ in range(180)):
        i = rnd.randrange(len(TICKERS))
        qty = rnd.randint(1, 8)
        sell = held[i] >= qty and rnd.random() < 0.25
        held[i] += -qty if sell else qty
        price = round(TICKERS[i][2] * rnd.uniform(0.8, 1.25), 0 if TICKERS[i][2] > 1000 else 2)
        out.append((date(2024, 12, 1) + timedelta(days=off), "SELL" if sell else "BUY", TICKERS[i][0], qty, price))
    return out


def build(kind: str) -> list[tuple[str, str]]:
    step = "DAILY" if kind == "daily" else "WEEKLY"
    days = ([END - timedelta(days=k) for k in range(729, -1, -1)] if kind == "daily"
            else [date(2026, 11, 27) - timedelta(days=7 * k) for k in range(104, -1, -1)])
    n, first = len(days), 5
    last = first + n - 1
    wb = Workbook()

    # ------------------------------------------------------------ Trades
    tr = wb.active
    tr.title = "Trades"
    for j, h in enumerate(["Date", "Type", "Ticker", "Qty", "Price", "Signed qty"]):
        tr.cell(4, 1 + j, h)
    rows = trades()
    assert len(rows) <= TRADE_LAST - 4
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            tr.cell(5 + i, 1 + j, v)
    T = {c: f"Trades!${c}$5:${c}${TRADE_LAST}" for c in "ABCDEF"}
    tr["F5"] = f'=ARRAYFORMULA(IF($B$5:$B${TRADE_LAST}="SELL",-$D$5:$D${TRADE_LAST},$D$5:$D${TRADE_LAST}))'

    # ------------------------------------------------------------ Prices
    pr = wb.create_sheet("Prices")
    for i, t in enumerate([t[0] for t in TICKERS] + [FX]):
        pr.cell(1, 1 + 3 * i, t)
        pr.cell(2, 1 + 3 * i, "=" + gf(t, FETCH_FROM, FETCH_TO, step))
    fx = len(TICKERS)
    pr.cell(PRICE_LAST, 3 * (fx + 1) + 1, "end")  # sets the sheet's height and width before the results spill

    # ------------------------------------------------------------ History
    hi = wb.create_sheet("History")
    hi["A4"] = "Date"
    for k, day in enumerate(days):
        hi.cell(first + k, 1, day)
    dates = f"$A${first}:$A${last}"
    q0, c0 = 2, 2 + len(TICKERS)          # first quantity column (B), first close column (L)
    fxc = col(c0 + len(TICKERS))          # V
    tot, tot_all = col(c0 + len(TICKERS) + 1), col(c0 + len(TICKERS) + 2)   # W, X
    # The lookup key is the end of the day: history rows carry a time of day (16:00 for a US close).
    look = "=ARRAYFORMULA(VLOOKUP({dates}+0.99999,{a}:{b},2,TRUE))"
    terms = []
    for i, (t, usd, _) in enumerate(TICKERS):
        qc, cc = col(q0 + i), col(c0 + i)
        hi.cell(3, q0 + i, t)
        hi.cell(4, q0 + i, "qty")
        hi.cell(3, c0 + i, t)
        hi.cell(4, c0 + i, "close")
        # MAP, not ARRAYFORMULA: SUMIFS does not spread over an array of criteria (same as perf-*.xlsx).
        hi[f"{qc}{first}"] = f'=MAP({dates},LAMBDA(d,SUMIFS({T["F"]},{T["C"]},{qc}$3,{T["A"]},"<="&d)))'
        hi[f"{cc}{first}"] = look.format(dates=dates, a=block(i).split(":")[0], b=block(i, 1).split(":")[1])
        rng = lambda c: f"${c}${first}:${c}${last}"  # noqa: E731
        terms.append(f"{rng(qc)}*{rng(cc)}" + (f"*{rng(fxc)}" if usd else ""))
    hi[f"{fxc}3"], hi[f"{fxc}4"] = FX, "rate"
    hi[f"{fxc}{first}"] = look.format(dates=dates, a=block(fx).split(":")[0], b=block(fx, 1).split(":")[1])
    hi[f"{tot}4"], hi[f"{tot_all}4"] = "total KRW (valid tickers)", "total KRW (with the invalid ticker)"
    hi[f"{tot}{first}"] = "=ARRAYFORMULA(" + "+".join(terms[:INVALID]) + ")"
    hi[f"{tot_all}{first}"] = "=ARRAYFORMULA(" + "+".join(terms) + ")"

    # ------------------------------------------------------------ Probe
    pb = wb.create_sheet("Probe")
    for j, h in enumerate(["label", "value", "kind", "note"]):
        pb.cell(1, 1 + j, h)
    listed: list[tuple[str, str]] = []

    def put(label: str, formula: str | None, kind: str, note: str = "") -> int:
        r = len(listed) + 2
        pb.cell(r, 1, label)
        if formula is not None:
            pb.cell(r, 2, formula)
        pb.cell(r, 3, kind)
        pb.cell(r, 4, note)
        listed.append((f"Probe!B{r}", label))
        return r

    W, X = f"History!${tot}${first}:${tot}${last}", f"History!${tot_all}${first}:${tot_all}${last}"
    # B2:B9, the summary app.js polls. Keep these eight rows first and in this order.
    put("계산한 날 수", f"=COUNT(History!{dates})", "num", f"{n} 이어야 함")
    put("총자산이 숫자인 날 수", f"=COUNT({W})", "num", f"{n} 이면 전부 계산됨")
    put("총자산이 오류인 날 수", f"=SUMPRODUCT(--ISERROR({W}))", "num", "0 이 좋음")
    put("첫날 총자산 (원)", f"=History!${tot}${first}", "num", str(days[0]))
    put("마지막 날 총자산 (원)", f"=History!${tot}${last}", "num", str(days[-1]))
    put("없는 종목 넣은 총자산이 숫자인 날 수", f"=COUNT({X})", "num", "시세 하나가 #N/A 일 때")
    put("없는 종목 넣은 총자산이 오류인 날 수", f"=SUMPRODUCT(--ISERROR({X}))", "num")
    put("없는 종목 넣은 마지막 날 총자산", f"=History!${tot_all}${last}", "info", "오류 이름이 그대로 보이는지")
    assert len(listed) == 8

    names = {t[0]: i for i, t in enumerate(TICKERS)} | {FX: fx}
    four = ["KRX:005930", "KOSDAQ:247540", FX, "NASDAQ:AAPL"]
    span = f"{FETCH_FROM}~{END}, {step}"
    for t in four:
        put(f"{t} 2년 줄 수", f"=COUNT({block(names[t])})", "num", span)
    ten = (date(2016, 12, 1), date(2026, 12, 1))
    for t in four:
        put(f"{t} 10년 줄 수", f"=ROWS({gf(t, *ten)})-1", "num", "2016-12-01 부터, DAILY")
    for t in four:
        put(f"{t} 10년 중 가장 이른 날", f'=TEXT(INDEX({gf(t, *ten)},2,1),"yyyy-mm-dd")', "date", "2016-12-01 근처면 10년 다 옴")
    for t in ["KRX:005930", FX]:
        put(f"{t} 2000년부터 청했을 때 가장 이른 날",
            f'=TEXT(INDEX({gf(t, date(2000, 1, 1), ten[1])},2,1),"yyyy-mm-dd")', "date", "얼마나 옛날까지 오는가")
    for t in four:
        put(f"{t} 첫 줄 날짜·시각", f'=TEXT(INDEX({block(names[t])},1),"yyyy-mm-dd ddd hh:mm")', "date",
            "2024-11-16(토)부터 청함. 날짜가 하루 밀리는지")
    for t in four:
        put(f"{t} 마지막 줄 날짜·시각", f'=TEXT(MAX({block(names[t])}),"yyyy-mm-dd ddd hh:mm")', "date", f"{END} 까지 청함")
    for t in ["NASDAQ:AAPL", "KRX:005930", FX]:
        b = block(names[t])
        put(f"{t} 토·일 줄 수", f"=SUMPRODUCT(ISNUMBER({b})*(WEEKDAY({b},2)>=6))", "num", "0 이면 주말 줄 없음")
    for t, day, why in [("NASDAQ:AAPL", date(2025, 12, 25), "성탄절"), ("KRX:005930", date(2025, 10, 6), "추석"),
                        (FX, date(2025, 12, 25), "성탄절")]:
        b = block(names[t])
        put(f"{t} 휴장일 {day} 줄 수", f'=COUNTIFS({b},">="&{d(day)},{b},"<"&{d(day + timedelta(days=1))})', "num",
            f"{why}. 0 이면 휴장일 줄 없음 (주 단위 파일에서는 뜻 없음)")
    put("NVDA 2024-05-31 종가 (2024-06 10대1 분할 전)", f"=INDEX({gf('NASDAQ:NVDA', date(2024, 5, 31))},2,2)", "num",
        "분할 미반영이면 약 1,096 / 반영이면 약 110")
    put("GOOGL 2022-07-01 종가 (2022-07 20대1 분할 전)", f"=INDEX({gf('NASDAQ:GOOGL', date(2022, 7, 1))},2,2)", "num",
        "분할 미반영이면 약 2,175 / 반영이면 약 109")
    # Dated single-day calls: one per cell (control), inside MAP, inside BYROW; and live quotes inside MAP.
    three = [date(2026, 10, 13), date(2026, 10, 14), date(2026, 10, 15)]
    live = ["NASDAQ:AAPL", "KRX:005930", FX]
    for k in range(3):
        pb.cell(2 + k, 6, three[k])
        pb.cell(2 + k, 7, live[k])
    one = 'INDEX(GOOGLEFINANCE("NASDAQ:AAPL","close",{0}),2,2)'
    for k in range(3):
        put(f"날짜 넣은 조회, 칸마다 {three[k]}", "=" + one.format(f"$F${2 + k}"), "num", "MAP·BYROW 와 견줄 기준")
    for name, formula in [("MAP", f"=MAP($F$2:$F$4,LAMBDA(d,{one.format('d')}))"),
                          ("BYROW", f"=BYROW($F$2:$F$4,LAMBDA(r,{one.format('INDEX(r,1,1)')}))"),
                          ("MAP 현재가", '=MAP($G$2:$G$4,LAMBDA(t,GOOGLEFINANCE(t,"price")))')]:
        for k in range(3):
            what = live[k] if name == "MAP 현재가" else three[k]
            put(f"{name} 안 조회 {what}", formula if k == 0 else None, "num", "수식은 첫 칸에 하나, 아래로 펼쳐짐")
    for t in ["NASDAQ:AAPL", "KRX:005930", "KOSDAQ:247540"]:
        put(f"{t} 마지막 날 종가", f"=History!${col(c0 + names[t])}${last}", "num")
    put("USDKRW 마지막 날 환율", f"=History!${fxc}${last}", "num")
    held = sum((q if side == "BUY" else -q) for _, side, t, q, _ in rows if t == "NASDAQ:AAPL")
    put("AAPL 마지막 날 수량", f"=History!${col(q0)}${last}", "num", f"파이썬 계산 {held}")
    if kind == "daily":
        sunday = first + days.index(date(2026, 11, 29))
        put("AAPL 일요일(2026-11-29) 종가", f"=History!${col(c0)}${sunday}", "num", "직전 금요일 종가가 와야 함")

    wb.save(OUT / f"history-{kind}.xlsx")
    return listed


for kind in ("daily", "weekly"):
    print(f"history-{kind}.xlsx")
    for addr, label in build(kind):
        print(f"  {addr:11} {label}")
