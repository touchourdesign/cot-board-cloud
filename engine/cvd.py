# -*- coding: utf-8 -*-
"""True CVD from Binance spot daily klines archive -> data/*_cvd.csv blocks.

Markets:
- paxg: PAXGUSDT (tokenized gold proxy)
- eur : EURUSDT + EURUSDC summed (EUR flow proxy)

kline cols: 0 open_time, 7 quote_volume, 10 taker_buy_quote,
11 ignore. Delta = 2*taker_buy_quote - quote_volume (taker buy - taker sell).
"""
import csv
import datetime as dt
import io
import sys
import time
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BASE = "https://data.binance.vision/data/spot"
HDRS = {"User-Agent": "Mozilla/5.0"}
BACKFILL_DAYS = 365
MARKETS = [
    dict(key="paxg", csv="paxg_cvd.csv", symbols=["PAXGUSDT"]),
    dict(key="eur", csv="eur_cvd.csv", symbols=["EURUSDT", "EURUSDC"]),
]


def fetch_zip_text(url, tries=3):
    last = None
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers=HDRS)
            raw = urllib.request.urlopen(req, timeout=60).read()
            if not raw:
                return None
            z = zipfile.ZipFile(io.BytesIO(raw))
            return z.read(z.namelist()[0]).decode("utf-8", "replace")
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            last = e
        except Exception as e:
            last = e
        time.sleep(2 * (i + 1))
    print("skip (fetch failed):", url, last)
    return None


def parse_klines(txt):
    out = {}
    for r in csv.reader(io.StringIO(txt or "")):
        if len(r) < 11:
            continue
        try:
            ts = int(r[0])
            qv = float(r[7])
            tb = float(r[10])
        except ValueError:
            continue
        if ts >= 10**14:  # Binance archives switched to microseconds
            ts //= 1000
        if ts < 1_500_000_000_000 or ts > 2_000_000_000_000 or qv <= 0:
            continue
        day = dt.date(1970, 1, 1) + dt.timedelta(days=ts // 86400000)
        buy = round(tb, 2)
        sell = round(qv - tb, 2)
        out[day.isoformat()] = (buy, sell)
    return out


def daily_url(sym, day):
    return f"{BASE}/daily/klines/{sym}/1d/{sym}-1d-{day.isoformat()}.zip"


def monthly_url(sym, ym):
    return f"{BASE}/monthly/klines/{sym}/1d/{sym}-1d-{ym}.zip"


def months(start, end):
    cur = dt.date(start.year, start.month, 1)
    while cur <= end:
        yield cur
        cur = dt.date(cur.year + (1 if cur.month == 12 else 0),
                      1 if cur.month == 12 else cur.month + 1, 1)


def merge(dst, src):
    added = 0
    for day, (b, s) in src.items():
        if day in dst:
            dst[day] = (round(dst[day][0] + b, 2), round(dst[day][1] + s, 2))
        else:
            dst[day] = (b, s)
            added += 1
    return added


def load_have(path):
    have = {}
    if path.exists():
        with open(path, encoding="utf-8") as f:
            for r in csv.DictReader(f):
                try:
                    have[r["date"]] = (float(r["buy_quote"]), float(r["sell_quote"]))
                except (KeyError, ValueError, TypeError):
                    continue
    return have


def sync_market(mk, yesterday):
    path = ROOT / "data" / mk["csv"]
    have = load_have(path)
    added = 0
    if not have:
        start = yesterday - dt.timedelta(days=BACKFILL_DAYS)
        for ym_start in months(start, yesterday):
            ym = ym_start.strftime("%Y-%m")
            for sym in mk["symbols"]:
                if (ym_start.year, ym_start.month) == (yesterday.year, yesterday.month):
                    day = max(ym_start, start)
                    while day <= yesterday:
                        added += merge(have, parse_klines(fetch_zip_text(daily_url(sym, day))))
                        day += dt.timedelta(days=1)
                else:
                    added += merge(have, parse_klines(fetch_zip_text(monthly_url(sym, ym))))
        print(mk["key"], "backfill:", added, "days")
    else:
        last = dt.date.fromisoformat(max(have))
        day = last + dt.timedelta(days=1)
        while day <= yesterday:
            for sym in mk["symbols"]:
                added += merge(have, parse_klines(fetch_zip_text(daily_url(sym, day))))
            day += dt.timedelta(days=1)
        print(mk["key"], "daily catch-up:", added, "days")

    rows = [[k, f"{have[k][0]:.2f}", f"{have[k][1]:.2f}", f"{have[k][0] - have[k][1]:.2f}"]
            for k in sorted(have)]
    if not rows:
        print(mk["key"], "no data")
        return False
    if path.exists() and added == 0:
        print(mk["key"], "no new day after", rows[-1][0])
        return True
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["date", "buy_quote", "sell_quote", "delta"])
        w.writerows(rows)
    last = rows[-1]
    print(mk["key"], "rows:", len(rows), "latest:", last[0], "buy", last[1],
          "sell", last[2], "delta", last[3])
    return True


def main():
    yesterday = dt.datetime.now(dt.timezone.utc).date() - dt.timedelta(days=1)
    ok = True
    for mk in MARKETS:
        try:
            ok = sync_market(mk, yesterday) and ok
        except Exception as e:
            print(mk["key"], "failed:", e)
            ok = False
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
