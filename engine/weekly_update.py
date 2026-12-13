# -*- coding: utf-8 -*-
"""Weekly job: append a new CFTC COT week to data/COT_DATA.xlsx (openpyxl only)."""
import csv
import datetime as dt
import json
import re
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
WB = ROOT / "data" / "COT_DATA.xlsx"

LEGACY = "https://publicreporting.cftc.gov/resource/6dca-aqww.json"
TFF = "https://publicreporting.cftc.gov/resource/gpe5-46if.json"
DISAGG = "https://publicreporting.cftc.gov/resource/72hh-3qpy.json"
YAHOO = "https://query1.finance.yahoo.com/v8/finance/chart/{sym}?range=1mo&interval=1d"

MARKETS = [
    dict(sheet="USD",   name="USD",   legacy="098662", extra="tff", price="DX-Y.NYB", wcol="J", layout="tff"),
    dict(sheet="EUR",   name="EUR",   legacy="099741", extra="tff", price="EURUSD=X",  wcol="C", layout="fx"),
    dict(sheet="GBP",   name="GBP",   legacy="096742", extra="tff", price="GBPUSD=X",  wcol="D", layout="fx"),
    dict(sheet="CAD",   name="CAD",   legacy="090741", extra="tff", price="CAD=X",     wcol="E", layout="fx"),
    dict(sheet="AUD",   name="AUD",   legacy="232741", extra="tff", price="AUDUSD=X",  wcol="F", layout="fx"),
    dict(sheet="NZD",   name="NZD",   legacy="112741", extra="tff", price="NZDUSD=X",  wcol="G", layout="fx"),
    dict(sheet="CHF",   name="CHF",   legacy="092741", extra="tff", price="CHF=X",     wcol="H", layout="fx"),
    dict(sheet="JPY",   name="JPY",   legacy="097741", extra="tff", price="JPY=X",     wcol="I", layout="fx"),
    dict(sheet="XAU",   name="XAU",   legacy="088691", extra="mm",  price="GC=F",     wcol="K", layout="tff"),
    dict(sheet="NQ100", name="NQ100", legacy="209742", extra="tff", price="NQ=F",     wcol="L", layout="tff"),
    dict(sheet="Oil",   name="Oil",   legacy="067411", extra="mm",  price="CL=F",     wcol="M", layout="tff"),
]
WEEKLY_COLS = ["EUR", "GBP", "CAD", "AUD", "NZD", "CHF", "JPY", "USD", "XAU", "NQ100", "Oil"]
CSV_COL = {n: n for n in ["USD", "XAU", "NQ100", "Oil"]}
CSV_COL.update({"EUR": "EURUSD", "GBP": "GBPUSD", "CAD": "USDCAD", "AUD": "AUDUSD",
                "NZD": "NZDUSD", "CHF": "USDCHF", "JPY": "USDJPY"})
DAILY_CSV = ROOT / "data" / "daily_close.csv"


def jget(url, tries=3):
    last = None
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            return json.load(urllib.request.urlopen(req, timeout=40))
        except Exception as e:
            last = e
            time.sleep(3 * (i + 1))
    raise RuntimeError(f"fetch failed {url}: {last}")


def soc(base, where, limit=60):
    q = urllib.parse.urlencode({"$where": where, "$limit": str(limit)})
    return jget(f"{base}?{q}")


def fetch_cftc(rd=None):
    if rd is None:
        rows = jget(f"{LEGACY}?{urllib.parse.urlencode({'$select': 'report_date_as_yyyy_mm_dd', '$order': 'report_date_as_yyyy_mm_dd DESC', '$limit': '1'})}")
        rd = rows[0]["report_date_as_yyyy_mm_dd"][:10]
    out = {"report_date": rd, "legacy": {}, "extra": {}}
    codes = ",".join(f"'{m['legacy']}'" for m in MARKETS)
    for x in soc(LEGACY, f"report_date_as_yyyy_mm_dd='{rd}T00:00:00.000' AND cftc_contract_market_code IN({codes})"):
        out["legacy"][x["cftc_contract_market_code"]] = x
    tff_codes = ",".join(f"'{m['legacy']}'" for m in MARKETS if m["extra"] == "tff")
    for x in soc(TFF, f"report_date_as_yyyy_mm_dd='{rd}T00:00:00.000' AND cftc_contract_market_code IN({tff_codes})"):
        out["extra"][x["cftc_contract_market_code"]] = ("tff", x)
    mm_codes = ",".join(f"'{m['legacy']}'" for m in MARKETS if m["extra"] == "mm")
    for x in soc(DISAGG, f"report_date_as_yyyy_mm_dd='{rd}T00:00:00.000' AND cftc_contract_market_code IN({mm_codes})"):
        out["extra"][x["cftc_contract_market_code"]] = ("mm", x)
    missing = [m["name"] for m in MARKETS if m["legacy"] not in out["legacy"] or m["legacy"] not in out["extra"]]
    if missing:
        raise RuntimeError("CFTC incomplete: " + ", ".join(missing))
    return out


def report_dates_after(cur):
    q = urllib.parse.urlencode({
        "$select": "distinct report_date_as_yyyy_mm_dd",
        "$where": f"report_date_as_yyyy_mm_dd>'{cur.isoformat()}T00:00:00.000'",
        "$order": "report_date_as_yyyy_mm_dd ASC",
        "$limit": "12",
    })
    return sorted({r["report_date_as_yyyy_mm_dd"][:10] for r in jget(f"{LEGACY}?{q}")})


def weekly_close(sym, day):
    res = jget(YAHOO.format(sym=urllib.parse.quote(sym)))["chart"]["result"][0]
    q = res["indicators"]["quote"][0]
    best = None
    for i, t in enumerate(res["timestamp"]):
        c = q["close"][i]
        if c is None:
            continue
        d = dt.datetime.fromtimestamp(t, dt.timezone.utc).date()
        if d <= day and (best is None or d >= best[0]):
            best = (d, float(c))
    return best[1] if best else None


def num(v):
    return int(float(v))


def build_rows(cftc, csvrows):
    rd = dt.datetime.strptime(cftc["report_date"], "%Y-%m-%d").date()
    csv_day = csvrows.get(rd.isoformat())
    rows = {}
    for m in MARKETS:
        lg = cftc["legacy"][m["legacy"]]
        kind, ex = cftc["extra"][m["legacy"]]
        if kind == "tff":
            el, es = num(ex["lev_money_positions_long"]), num(ex["lev_money_positions_short"])
        else:
            el, es = num(ex["m_money_positions_long_all"]), num(ex["m_money_positions_short_all"])
        if csv_day and csv_day[CSV_COL[m["name"]]]:
            p = float(csv_day[CSV_COL[m["name"]]])
        else:
            p = weekly_close(m["price"], rd)
        if p is None:
            raise RuntimeError(f"no price for {m['name']} {rd}")
        rows[m["name"]] = dict(oi=num(lg["open_interest_all"]),
                               nc_l=num(lg["noncomm_positions_long_all"]),
                               nc_s=num(lg["noncomm_positions_short_all"]),
                               c_l=num(lg["comm_positions_long_all"]),
                               c_s=num(lg["comm_positions_short_all"]),
                               s_l=num(lg["nonrept_positions_long_all"]),
                               s_s=num(lg["nonrept_positions_short_all"]),
                               extra_l=el, extra_s=es, price=round(p, 5))
    return rd, rows


def latest_wb_date(wb):
    dates = []
    for m in MARKETS:
        v = wb[m["sheet"]]["B2"].value
        if isinstance(v, dt.datetime):
            v = v.date()
        if v:
            dates.append(v)
    return max(dates) if dates else None


def shift_down(ws, first_row, last_row, ncol):
    mat = [[ws.cell(r, c).value for c in range(1, ncol + 1)] for r in range(first_row, last_row + 1)]
    for i, row in enumerate(mat):
        for c, v in enumerate(row, 1):
            ws.cell(first_row + 1 + i, c).value = v


def grow_tables(ws, new_last):
    """Extend any table (K1:N53 style) so the shifted-out bottom row stays in range."""
    for t in ws.tables.values():
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)$", t.ref)
        if not m:
            continue
        c1, r1, c2, r2 = m.groups()
        if int(r2) < new_last:
            t.ref = f"{c1}{r1}:{c2}{new_last}"
            if t.autoFilter is not None and t.autoFilter.ref:
                t.autoFilter.ref = t.ref


def apply_week(wb, rd, rows):
    wc = wb["COT_Weekly_Close"]
    last = wc.max_row
    while last > 1 and wc.cell(last, 1).value is None:
        last -= 1
    shift_down(wc, 2, last, 13)
    wc.cell(2, 1).value = dt.datetime(rd.year, rd.month, rd.day)
    wc.cell(2, 2).value = dt.datetime(rd.year, rd.month, rd.day)
    for i, n in enumerate(WEEKLY_COLS):
        wc.cell(2, 3 + i).value = rows[n]["price"]

    for m in MARKETS:
        ws = wb[m["sheet"]]
        fx = m["layout"] == "fx"
        ncol = 14 if fx else 13
        last = ws.max_row
        while last > 1 and ws.cell(last, 2).value is None:
            last -= 1
        shift_down(ws, 2, last, ncol)
        grow_tables(ws, last + 1)
        for r in range(2, last + 2):
            if fx:
                ws.cell(r, 11).value = f"=COT_Weekly_Close!{m['wcol']}{r}"
                ws.cell(r, 10).value = f"=1/K{r}"
                ws.cell(r, 14).value = f'=IF(L{r}="","",L{r}-M{r})'
            else:
                ws.cell(r, 10).value = f"=COT_Weekly_Close!{m['wcol']}{r}"
                ws.cell(r, 13).value = f'=IF(K{r}="","",K{r}-L{r})'
        d = rows[m["name"]]
        label = ws.cell(3, 1).value or m["name"].upper()
        dtv = dt.datetime(rd.year, rd.month, rd.day)
        for c, v in enumerate([label, dtv, d["oi"], d["nc_l"], d["nc_s"], d["c_l"], d["c_s"], d["s_l"], d["s_s"]], 1):
            ws.cell(2, c).value = v
        if fx:
            ws.cell(2, 12).value = d["extra_l"]
            ws.cell(2, 13).value = d["extra_s"]
        else:
            ws.cell(2, 11).value = d["extra_l"]
            ws.cell(2, 12).value = d["extra_s"]


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else WB
    wb = openpyxl.load_workbook(path)  # formulas preserved
    try:
        cur = latest_wb_date(wb)
        with open(DAILY_CSV, encoding="utf-8") as f:
            csvrows = {r["date"]: r for r in csv.DictReader(f)}
        pending = report_dates_after(cur) if cur else []
        if not pending:
            print(f"uptodate: no report after {cur}")
            return
        for rd_s in pending:
            rd = dt.datetime.strptime(rd_s, "%Y-%m-%d").date()
            rd, rows = build_rows(fetch_cftc(rd_s), csvrows)
            apply_week(wb, rd, rows)
            print(f"applied report {rd}")
        wb.save(path)
    finally:
        wb.close()


if __name__ == "__main__":
    sys.exit(main())
