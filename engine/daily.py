# -*- coding: utf-8 -*-
"""Daily job: append a new daily-close row (Yahoo + ECB) to data/daily_close.csv."""
import csv
import datetime as dt
import json
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CSV = ROOT / "data" / "daily_close.csv"
COLS = ["EURUSD", "GBPUSD", "USDCAD", "AUDUSD", "NZDUSD", "USDCHF", "USDJPY", "USD", "XAU", "NQ100", "Oil"]
YAHOO = "https://query1.finance.yahoo.com/v8/finance/chart/{sym}?interval=1d&range=1mo"
FX_URL = "https://api.frankfurter.app/{date}?from=USD"
YMAP = {"USD": "DX-Y.NYB", "XAU": "GC=F", "NQ100": "^NDX", "Oil": "CL=F"}
VOLCOLS = ["VOL_XAU", "VOL_NQ", "VOL_OIL", "VOL_EUR", "VOL_GBP", "VOL_AUD", "VOL_JPY", "VOL_CHF", "VOL_CAD"]
VYMAP = {"VOL_XAU": "GLD", "VOL_NQ": "QQQ", "VOL_OIL": "USO", "VOL_EUR": "FXE",
         "VOL_GBP": "FXB", "VOL_AUD": "FXA", "VOL_JPY": "FXY", "VOL_CHF": "FXF", "VOL_CAD": "FXC"}


def jget(url, tries=3):
    last = None
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            return json.load(urllib.request.urlopen(req, timeout=40))
        except Exception as e:  # rate limit / transient
            last = e
            time.sleep(3 * (i + 1))
    raise RuntimeError(f"fetch failed {url}: {last}")


def closes(sym):
    res = jget(YAHOO.format(sym=urllib.parse.quote(sym)))["chart"]["result"][0]
    q = res["indicators"]["quote"][0]
    out, vols = {}, {}
    for i, t in enumerate(res["timestamp"]):
        c = q["close"][i]
        if c is None:
            continue
        d = dt.datetime.fromtimestamp(t, dt.timezone.utc).date()
        out[d] = float(c)
        v = q["volume"][i]
        if v:
            vols[d] = int(v)
    return out, vols


def fx_for(day):
    d = jget(FX_URL.format(date=day.isoformat()))
    if d.get("date") != day.isoformat():
        return None
    r = d["rates"]
    inv = lambda x: round(1.0 / x, 6)  # noqa: E731
    return {
        "EURUSD": inv(r["EUR"]), "GBPUSD": inv(r["GBP"]), "USDCAD": r["CAD"],
        "AUDUSD": inv(r["AUD"]), "NZDUSD": inv(r["NZD"]), "USDCHF": r["CHF"], "USDJPY": r["JPY"],
    }


def main():
    rows = list(csv.reader(open(CSV, encoding="utf-8")))
    header, body = rows[0], rows[1:]
    for c in VOLCOLS:
        if c not in header:
            header.append(c)
    body = [r + [""] * (len(header) - len(r)) for r in body]
    last_date = dt.date.fromisoformat(body[-1][0])
    series = {s: closes(s) for s in set(list(YMAP.values()) + list(VYMAP.values()))}
    px = {k: series[s][0] for k, s in YMAP.items()}
    vx = {k: series[s][1] for k, s in VYMAP.items()}
    g = px["XAU"]
    now = dt.datetime.now(dt.timezone.utc)
    added = 0
    for day in sorted(g):
        if day <= last_date:
            continue
        # Futures day D closes at 22:00 UTC (CME halt; price frozen until 23:00)
        # — append once the bar has settled, but not before 22:05 UTC on D.
        if now < dt.datetime.combine(day, dt.time(22, 5), tzinfo=dt.timezone.utc):
            print("forming bar, skip", day)
            continue
        if not all(day in px[k] for k in YMAP):
            continue
        try:
            fx = fx_for(day)
        except Exception as e:
            print("fx skip", day, e)
            continue
        if fx is None:
            print("fx not business day", day)
            continue
        row = [day.isoformat(), fx["EURUSD"], fx["GBPUSD"], fx["USDCAD"], fx["AUDUSD"],
               fx["NZDUSD"], fx["USDCHF"], fx["USDJPY"], round(px["USD"][day], 2),
               round(px["XAU"][day], 2), round(px["NQ100"][day], 4), round(px["Oil"][day], 2)]
        row += [vx[c].get(day, "") for c in VOLCOLS]
        body.append(row)
        added += 1
        print("append", row)
    # Yahoo finalizes futures volume with a lag (newest bar repeats the prior day's
    # figure); rewrite VOL cells for recent rows so the ratio self-heals.
    hdr_idx = {c: header.index(c) for c in VOLCOLS}
    recent = set(sorted(g)[-10:])
    refreshed = 0
    for r in body:
        try:
            d = dt.date.fromisoformat(r[0])
        except ValueError:
            continue
        if d not in recent:
            continue
        for c in VOLCOLS:
            v = vx[c].get(d)
            if v and str(r[hdr_idx[c]]) != str(v):
                r[hdr_idx[c]] = v
                refreshed += 1
    if refreshed:
        print("refreshed volume cells:", refreshed)
    if not added and not refreshed:
        print(f"no new trading day after {last_date}")
        return
    with open(CSV, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(body)
    print("csv rows:", len(body), "latest:", body[-1][0])


if __name__ == "__main__":
    sys.exit(main())
