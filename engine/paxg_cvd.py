# -*- coding: utf-8 -*-
"""PAXGUSDT (Binance spot) daily taker buy/sell -> true Delta & CVD for gold proxy.

Source: data.binance.vision daily/monthly klines archives (free, no API key).
kline columns: open_time, open, high, low, close, volume, close_time, quote_volume,
count, taker_buy_base, taker_buy_quote, ignore. Delta = 2*taker_buy_quote - quote_volume.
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
CSV = ROOT / "data" / "paxg_cvd.csv"
SYM = "PAXGUSDT"
BASE = "https://data.binance.vision/data/spot"
HDRS = {"User-Agent": "Mozilla/5.0"}
BACKFILL_DAYS = 365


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


def daily_url(day):
    return f"{BASE}/daily/klines/{SYM}/1d/{SYM}-1d-{day.isoformat()}.zip"


def monthly_url(ym):
    return f"{BASE}/monthly/klines/{SYM}/1d/{SYM}-1d-{ym}.zip"


def main():
    today = dt.datetime.now(dt.timezone.utc).date()
    yesterday = today - dt.timedelta(days=1)
    have = {}
    if CSV.exists():
        for r in csv.DictReader(open(CSV, encoding="utf-8")):
            try:
                have[r["date"]] = (float(r["buy_quote"]), float(r["sell_quote"]))
            except (KeyError, ValueError):
                continue
    added = 0
    if not have:
        start = yesterday - dt.timedelta(days=BACKFILL_DAYS)
        cur = dt.date(start.year, start.month, 1)
        while cur <= yesterday:
            ym = cur.strftime("%Y-%m")
            if (cur.year, cur.month) == (yesterday.year, yesterday.month):
                day = cur
                while day <= yesterday:
                    t = fetch_zip_text(daily_url(day))
                    got = parse_klines(t)
                    added += len(set(got) - set(have.keys()))
                    have.update(got)
                    day += dt.timedelta(days=1)
            else:
                txt = fetch_zip_text(monthly_url(ym))
                got = parse_klines(txt)
                added += len(set(got) - set(have.keys()))
                have.update(got)
            if cur.month == 12:
                cur = dt.date(cur.year + 1, 1, 1)
            else:
                cur = dt.date(cur.year, cur.month + 1, 1)
        print("backfill:", added, "days")
    else:
        last = dt.date.fromisoformat(max(have))
        day = last + dt.timedelta(days=1)
        while day <= yesterday:
            t = fetch_zip_text(daily_url(day))
            got = parse_klines(t)
            if got:
                added += len(set(got) - set(have.keys()))
                have.update(got)
            day += dt.timedelta(days=1)
        print("daily catch-up:", added, "days")

    rows = []
    for k in sorted(have):
        buy, sell = have[k]
        rows.append([k, f"{buy:.2f}", f"{sell:.2f}", f"{buy - sell:.2f}"])
    if not rows:
        print("no data")
        return 1
    if CSV.exists() and added == 0:
        old = list(csv.reader(open(CSV, encoding="utf-8")))
        print("no new day after", old[-1][0] if len(old) > 1 else "?")
        return 0
    CSV.parent.mkdir(parents=True, exist_ok=True)
    with open(CSV, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["date", "buy_quote", "sell_quote", "delta"])
        w.writerows(rows)
    last = rows[-1]
    print("rows:", len(rows), "latest:", last[0], "buy", last[1], "sell", last[2], "delta", last[3])
    return 0


if __name__ == "__main__":
    sys.exit(main())
