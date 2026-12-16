# -*- coding: utf-8 -*-
"""Build static COT board site (public/index.html + charts) from repo data."""
import csv
import html
import json
import re
import sys
import urllib.parse
import urllib.request
import datetime
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
DIST = ROOT / "public"
CHARTS = DIST / "charts"
WB = ROOT / "data" / "COT_DATA.xlsx"
CSV = ROOT / "data" / "daily_close.csv"
EW_FILE = ROOT / "data" / "ew_count.json"
LEVELS_FILE = ROOT / "data" / "pair_levels.json"
TH_MON = ["", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]

THAI = {"USD": "ดอลลาร์", "EUR": "ยูโร", "GBP": "ปอนด์", "CAD": "แคนาดา", "AUD": "ออสซี่",
        "NZD": "นิวซีแลนด์", "CHF": "ฟรังค์", "JPY": "เยน", "XAU": "ทองคำ", "NQ100": "แนสแดก", "Oil": "น้ำมัน"}
PRICE_MAP = {"USD": ("DXY", "USD"), "EUR": ("EURUSD", "EURUSD"), "GBP": ("GBPUSD", "GBPUSD"),
             "CAD": ("USDCAD", "USDCAD"), "AUD": ("AUDUSD", "AUDUSD"), "NZD": ("NZDUSD", "NZDUSD"),
             "CHF": ("USDCHF", "USDCHF"), "JPY": ("USDJPY", "USDJPY"),
             "XAU": ("GC=F", "XAU"), "NQ100": ("^NDX", "NQ100"), "Oil": ("CL=F", "Oil")}


def th_date(d):
    return f"{d.day} {TH_MON[d.month]} {d.year + 543}"


def esc(v):
    return html.escape(str(v)) if v is not None else ""


def num(v, dec=0, sign=False):
    if v is None or isinstance(v, str):
        try:
            v = float(v)
        except Exception:
            return "—"
    s = f"{v:,.{dec}f}"
    if sign and v > 0:
        s = "+" + s
    return s


def pct(v, dec=1, sign=True):
    try:
        v = float(v)
    except Exception:
        return "—"
    return (f"{v:+.{dec}f}%" if sign else f"{v:.{dec}f}%")


def fx_usd_per(ccy, row):
    ccy = str(ccy or "").upper()
    if ccy == "USD":
        return 1.0
    if ccy in ("EUR", "GBP", "AUD", "NZD"):
        return row.get(ccy + "USD")
    if ccy in ("CAD", "CHF", "JPY"):
        v = row.get("USD" + ccy)
        return (1.0 / v) if v else None
    return None


def pair_quote(pair, row):
    pair = str(pair or "").upper().strip()
    if len(pair) != 6:
        return None
    a, b = fx_usd_per(pair[:3], row), fx_usd_per(pair[3:], row)
    if not a or not b:
        return None
    return a / b


def fetch_yahoo_last(yh_sym):
    """Last + previous daily close from Yahoo chart API -> (last, prev)."""
    url = ("https://query1.finance.yahoo.com/v8/finance/chart/"
           f"{urllib.parse.quote(yh_sym)}?interval=1d&range=5d")
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        res = json.load(urllib.request.urlopen(req, timeout=25))["chart"]["result"][0]
        cl = [c for c in res["indicators"]["quote"][0]["close"] if c is not None]
        if cl:
            return cl[-1], (cl[-2] if len(cl) >= 2 else None)
    except Exception as e:
        print("quote fail", yh_sym, e)
    return None, None


def fetch_pair_quote(pair):
    """Last daily-bar close from Yahoo for FX pair (e.g. AUDNZD=X) -> (last, prev)."""
    return fetch_yahoo_last(pair + "=X")


def apply_pair_quotes(d):
    pairs = [str(b["pair"]).upper() for b in d.get("board", [])]
    if not pairs:
        return
    quotes = {}
    with ThreadPoolExecutor(max_workers=6) as ex:
        for p, (px, prev) in zip(pairs, ex.map(fetch_pair_quote, pairs)):
            quotes[p] = (px, prev)
    for b in d["board"]:
        px, prev = quotes.get(str(b["pair"]).upper(), (None, None))
        if px:
            b["px"] = px
            b["px_chg"] = ((px / prev - 1) * 100) if prev else None
            b["px_src"] = "yahoo"
        else:
            b["px_src"] = "cross"


def apply_asset_quotes(d):
    q = {}
    fut, pfut = fetch_yahoo_last("GC=F")
    if fut:
        spot = None
        try:
            req = urllib.request.Request("https://api.gold-api.com/price/XAU",
                                         headers={"User-Agent": "Mozilla/5.0"})
            spot = float(json.load(urllib.request.urlopen(req, timeout=20))["price"])
        except Exception as e:
            print("spot fail", e)
        if spot and spot > 0 and abs(fut - spot) < 0.05 * fut:
            basis = fut - spot
            prev = (pfut - basis) if pfut else None
            q["XAU"] = dict(px=spot, chg=((spot / prev - 1) * 100) if prev else None, code="สปอต")
        else:
            q["XAU"] = dict(px=fut, chg=((fut / pfut - 1) * 100) if pfut else None, code="GC=F")
    nq, pnq = fetch_yahoo_last("NQ=F")
    if nq:
        q["NQ100"] = dict(px=nq, chg=((nq / pnq - 1) * 100) if pnq else None, code="NQ=F")
    for key in ("XAU", "NQ100"):
        if key not in q:
            p = d["prices"].get(key) or {}
            q[key] = dict(px=p.get("price"), chg=p.get("chg"), code=p.get("code", ""))
    d["asset_q"] = q


def zone_alert_html(hits, nears, any_lv, updated, dec_fn, noun="คู่"):
    def item(it):
        key, zs, lv = it
        note = f' <span class="muted">· {esc(lv.get("note", ""))}</span>' if lv.get("note") else ""
        return (f'<b>{esc(key)}</b> {esc(zs["side"])} {num(zs["lo"], dec_fn(key))}–'
                f'{num(zs["hi"], dec_fn(key))}{note}')

    if hits:
        return ('<div class="zone-alert hit"><b>ถึงโซนที่รอแล้ว:</b> '
                + ' &nbsp;·&nbsp; '.join(item(it) for it in hits) + '</div>')
    if nears:
        return ('<div class="zone-alert near"><b>ใกล้โซน:</b> '
                + ' &nbsp;·&nbsp; '.join(item(it) for it in nears) + '</div>')
    if any_lv:
        return ('<div class="zone-alert far">'
                f'ยังไม่มี{noun}ไหนเข้าใกล้โซนที่รอ — ระดับอัปเดต {esc(updated or "—")}</div>')
    return ""


def load_levels():
    if LEVELS_FILE.exists():
        try:
            return json.loads(LEVELS_FILE.read_text(encoding="utf-8"))
        except Exception as e:
            print("pair_levels load fail", e)
    return {}


def zone_state(px, lv, near_pct):
    if not lv or px is None:
        return None
    try:
        lo, hi = float(lv.get("lo")), float(lv.get("hi"))
    except Exception:
        return None
    if lo > hi:
        lo, hi = hi, lo
    side = str(lv.get("side", "")).upper()
    if lo <= px <= hi:
        return dict(state="hit", lo=lo, hi=hi, side=side, gap=0.0, where="in")
    gap = (lo - px) if px < lo else (px - hi)
    pctd = gap / px * 100 if px else None
    st = "near" if (pctd is not None and pctd <= near_pct) else "far"
    return dict(state=st, lo=lo, hi=hi, side=side, gap=pctd, where=("below" if px < lo else "above"))


def load_csv():
    rows = []
    with open(CSV, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            rows.append({k: (v if k == "date" or v == "" else float(v)) for k, v in r.items()})
    return rows


def corr(xs, ys):
    n = len(xs)
    if n < 3:
        return None
    mx, my = sum(xs) / n, sum(ys) / n
    sx = sum((x - mx) ** 2 for x in xs) ** 0.5
    sy = sum((y - my) ** 2 for y in ys) ** 0.5
    if sx == 0 or sy == 0:
        return None
    return sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / (sx * sy)


def rets(vals, n):
    r = [vals[i] / vals[i - 1] - 1 for i in range(1, len(vals))]
    return r[-n:]


FLOW_CFG = [("XAU", "J", "VOL_XAU"), ("NQ100", "J", "VOL_NQ"),
            ("EUR", "K", "VOL_EUR"), ("Oil", "J", "VOL_OIL")]


def flow_stats(w, rows):
    """Weekly OI/NC from CFTC rows + daily volume ratio -> new-money flags."""
    out = []
    for sym, pcell, vcol in FLOW_CFG:
        ws = w[sym]
        p2, p3 = ws[f"{pcell}2"].value, ws[f"{pcell}3"].value
        oi2, oi3 = ws["C2"].value, ws["C3"].value
        nc2 = (ws["D2"].value or 0) - (ws["E2"].value or 0)
        nc3 = (ws["D3"].value or 0) - (ws["E3"].value or 0)
        vols = [r.get(vcol) for r in rows if r.get(vcol)]
        ratio = None
        if len(vols) >= 6:
            base = vols[-21:-1]
            ratio = vols[-1] / (sum(base) / len(base)) if sum(base) else None
        v_last = vols[-1] if vols else None
        v_prev = vols[-2] if len(vols) >= 2 else None
        v_chg = ((v_last / v_prev - 1) * 100) if (v_last and v_prev) else None
        if ratio is None:
            vlbl, vcls = "—", "neutral"
        elif ratio >= 1.2:
            vlbl, vcls = "หนุน", "up"
        elif ratio <= 0.8:
            vlbl, vcls = "เบา", "warn"
        else:
            vlbl, vcls = "ปกติ", "neutral"
        up = p2 is not None and p3 not in (None, 0) and p2 > p3
        oi_up = oi2 is not None and oi3 is not None and oi2 > oi3
        if up and oi_up:
            flag, cls, why = "เงินใหม่เข้า", "up", "OI เพิ่ม + ราคาขึ้น — เงินใหม่หนุน"
        elif up:
            flag, cls, why = "Short covering", "warn", "ราคาขึ้นแต่ OI ลด — ปิด short ไม่ใช่เงินใหม่"
        elif oi_up:
            flag, cls, why = "เงินใหม่ short", "down", "ราคาลง + OI เพิ่ม — เงินใหม่ฝั่ง short"
        else:
            flag, cls, why = "Long liquidation", "neutral", "ราคาลง + OI ลด — แค่ขายทำกำไร"
        out.append(dict(
            sym=sym, flag=flag, cls=cls, why=why,
            d_oi=(oi2 - oi3) if (oi2 is not None and oi3 is not None) else None,
            d_oi_pct=((oi2 / oi3 - 1) * 100) if (oi2 and oi3) else None,
            d_nc=nc2 - nc3, chg=((p2 / p3 - 1) * 100) if (p2 and p3) else None,
            ratio=ratio, vlbl=vlbl, vcls=vcls,
            v_last=v_last, v_prev=v_prev, v_chg=v_chg,
        ))
    return out


def vol_prev_html(f):
    if not f.get("v_last"):
        return ""
    prev = f.get("v_prev")
    if not prev:
        return f"volume {num(f['v_last'], 0)}"
    c = f.get("v_chg") or 0
    cls = "up" if c > 0 else ("down" if c < 0 else "muted")
    arrow = "▲" if c > 0 else ("▼" if c < 0 else "=")
    return (f"ล่าสุด {num(f['v_last'], 0)} · วันก่อน {num(prev, 0)} "
            f'<span class="{cls}">{arrow} {c:+.1f}%</span>')


def load():
    w = openpyxl.load_workbook(WB, data_only=True)

    qa = w["QA_Validation"]
    d = {}
    d["qa"] = (qa["B3"].value or "").strip()
    ts = qa["B4"].value
    d["qa_ts"] = ts

    rows = load_csv()
    latest = datetime.date.fromisoformat(rows[-1]["date"])
    d["daily_latest"] = th_date(latest)
    d["prices"] = {}
    for sym, (label, col) in PRICE_MAP.items():
        p2, p3 = rows[-1][col], rows[-2][col]
        chg = (p2 / p3 - 1) * 100 if p2 and p3 else None
        d["prices"][sym] = dict(code=label, price=p2, chg=chg)

    xau_d = w["XAU"]["B2"].value
    d["cot_week"] = f"{xau_d.day} {TH_MON[xau_d.month]} {xau_d.year}" if isinstance(xau_d, datetime.datetime) else ""

    dash = w["Dashboard"]
    d["anchor"] = dash["B3"].value
    d["cutoff"] = dash["D3"].value
    d["guard"] = dash["B18"].value
    d["board"] = []
    for r in range(7, 17):
        row = [dash.cell(r, c).value for c in range(1, 10)]
        if row[1]:
            d["board"].append(dict(rank=row[0], pair=row[1], verdict=row[2], side=row[3],
                                   flow=row[4], bias=row[5], corr=row[6], status=row[7], reason=row[8]))
    for b in d["board"]:
        p2 = pair_quote(b["pair"], rows[-1])
        p1 = pair_quote(b["pair"], rows[-2]) if len(rows) >= 2 else None
        b["px"] = p2
        b["px_chg"] = ((p2 / p1 - 1) * 100) if (p2 and p1) else None
    d["levels"] = load_levels()
    d["fund"] = []
    for r in range(33, 38):
        row = [dash.cell(r, c).value for c in range(1, 7)]
        if row[0]:
            d["fund"].append(dict(name=row[0], index=row[1], z=row[2], commz=row[3],
                                  status=row[4], advice=row[5]))

    ia = w["Institutional_Analytics"]
    d["cards"] = []
    for r in range(5, 16):
        row = [ia.cell(r, c).value for c in range(1, 13)]
        if not row[0]:
            continue
        d["cards"].append(dict(sym=row[0], net=row[2], index=row[3], z=row[4], pctl=row[5],
                               commz=row[6], d4w=row[7], d13w=row[8], mom=row[9],
                               status=row[10], meaning=row[11]))

    cor = w["Correlation"]
    th = (cor["B182"].value, cor["D182"].value, cor["F182"].value)

    def verdict(v):
        if v is None:
            return "—"
        if abs(v) >= th[0]:
            return "ตามกันชัด" if v > 0 else "สวนทางชัด"
        return "ปานกลาง" if abs(v) >= th[1] else "แยกทาง"

    xs = [r["XAU"] for r in rows]
    ns = [r["NQ100"] for r in rows]
    wb_val = {184: cor["B184"].value, 185: cor["B185"].value,
              190: cor["B190"].value, 191: cor["B191"].value}
    daily = {"Price 20D (daily)": 20, "Price 60D (daily)": 60,
             "Price 120D (daily)": 120, "Price 250D (daily)": 250}
    d["corr"] = []
    for r in range(184, 192):
        label = cor.cell(r, 1).value
        src = cor.cell(r, 3).value
        if label in daily:
            v = corr(rets(xs, daily[label]), rets(ns, daily[label]))
        else:
            v = wb_val.get(r)
        d["corr"].append(dict(label=label, value=v, src=src, verdict=verdict(v)))
    v20 = d["corr"][2]["value"]
    v46 = d["corr"][0]["value"]
    if v20 is None or v46 is None:
        d["corr_summary"] = "สรุป: รอข้อมูล"
    else:
        head = ("ไปด้วยกัน — ใช้ NQ ยืนยันจังหวะทองได้" if abs(v20) >= th[0] and v20 > 0
                else "สวนทางชัด — ใช้เป็นตัวกรองกลับทาง" if abs(v20) >= th[0]
                else "แยกทาง/อ่อน — อย่าใช้ NQ เป็นตัวยืนยัน เทรดตาม COT+EW")
        d["corr_summary"] = f"สรุป: {head} · เส้นฐาน 46W = {v46:.2f} · Δ20D−46W = {v20 - v46:+.2f}"
    d["corr_th"] = th
    d["flow"] = flow_stats(w, rows)

    plans = {}
    for name, key in (("XAU_Plan", "xau"), ("NQ_Plan", "nq")):
        ws = w[name]
        p = dict(title=ws["A1"].value, lead=ws["A2"].value, rows=[], alerts=[])
        for r in range(6, 13):
            p["rows"].append([ws.cell(r, c).value for c in range(1, 5)])
        p["scen"] = []
        for r in range(31, 34):
            row = [ws.cell(r, c).value for c in range(1, 6)]
            if row[0]:
                p["scen"].append(dict(name=row[0], bias=row[1], trigger=row[2],
                                      invalid=row[3], target=row[4]))
        for r in range(37, 48):
            row = [ws.cell(r, c).value for c in range(1, 4)]
            if row[0] is not None:
                p["alerts"].append(dict(price=row[0], kind=row[1], note=row[2]))
        plans[key] = p
    d["plans"] = plans
    w.close()
    return d


def ew_fill(text, meta):
    basis = meta.get("basis") or 0.0
    return re.sub(r"\{([0-9]+(?:\.[0-9]+)?)\}",
                  lambda m: f"{float(m.group(1)) - basis:,.1f}", text or "")


def ew_status(ew, meta):
    last = meta.get("last_fut")
    for chk in ew.get("checks", []):
        if last is None:
            break
        px, op = chk["px"], chk.get("op")
        ok = {"gt": last > px, "gte": last >= px, "lt": last < px, "lte": last <= px}.get(op)
        if ok:
            return chk.get("cls", "neutral"), chk.get("label", ""), ew_fill(chk.get("text", ""), meta)
    d = ew.get("default_status") or {}
    return d.get("cls", "neutral"), d.get("label", ""), ew_fill(d.get("text", ""), meta)


def load_ew():
    if EW_FILE.exists():
        try:
            return json.loads(EW_FILE.read_text(encoding="utf-8")).get("entries", {})
        except Exception as e:
            print("ew_count load fail", e)
    return {}


def render_charts():
    sys.path.insert(0, str(HERE))
    import ew_chart
    ew_all = load_ew()
    jobs = [("GC", "W1", "GC_W1.png", "ทองคำ GC — W1"),
            ("GC", "D1", "GC_D1.png", "ทองคำ GC — D1"),
            ("GC", "H1", "GC_H1.png", "ทองคำ GC — H1"),
            ("NQ", "D1", "NQ_D1.png", "Nasdaq NQ — D1")]
    out = []
    CHARTS.mkdir(parents=True, exist_ok=True)
    for sym, tf, fname, cap in jobs:
        ew = ew_all.get(f"{sym}:{tf}")
        try:
            res = ew_chart.render(sym, tf, CHARTS / fname, ew=ew)
            item = dict(file=f"charts/{fname}", cap=cap, meta=res)
            if ew:
                cls, label, text = ew_status(ew, res)
                item["ew"] = dict(updated=ew.get("updated", ""), title=ew.get("title", cap),
                                  headline=ew_fill(ew.get("headline", ""), res),
                                  bullets=[ew_fill(b, res) for b in ew.get("bullets", [])],
                                  panel=bool(ew.get("panel", True)),
                                  status_cls=cls, status_label=label, status_text=text)
            out.append(item)
            print("chart ok", fname, res["last"], res["last_date"], "ew" if ew else "")
        except Exception as e:
            print("chart fail", fname, e)
    return out


def chip(text, cls):
    return f'<span class="chip {cls}">{esc(text)}</span>'


def verdict_cls(v):
    v = str(v or "")
    if "TRADE LONG" in v or "LONG (flow)" in v:
        return "up"
    if "TRADE SHORT" in v or "SHORT (flow)" in v:
        return "down"
    if "AVOID" in v:
        return "warn"
    return "neutral"


def idx_state_cls(c):
    idx = c["index"] or 0
    if str(c["status"]) == "ปกติ":
        return "neutral"
    if idx >= 80:
        return "down"
    if idx <= 20:
        return "up"
    return "neutral"


def card_html(c, price):
    sym = c["sym"]
    p = price.get(sym, {})
    chg = p.get("chg")
    chg_cls = "up" if (chg or 0) > 0 else ("down" if (chg or 0) < 0 else "neutral")
    idx = c["index"] or 0
    return f"""
    <article class="card">
      <div class="card-top"><div><div class="sym">{esc(sym)}</div><div class="sub">{esc(THAI.get(sym, sym))}</div></div>
        {chip(c["status"], idx_state_cls(c))}</div>
      <div class="price">{num(p.get("price"), 2 if sym in ("USD", "XAU", "NQ100", "Oil", "JPY") else 4)} <span class="code">{esc(p.get("code", ""))}</span></div>
      <div class="chg {chg_cls}">{pct(chg, 2)} <span class="muted">vs ปิดก่อน</span></div>
      <div class="meter"><div class="meter-label"><span>COT Index 46W</span><b>{num(idx, 0)}</b></div>
        <div class="meter-bar"><i style="width:{max(2, min(100, idx)):.1f}%"></i></div></div>
      <dl class="kv">
        <div><dt>Net NC</dt><dd>{num(c["net"], 0, True)}</dd></div>
        <div><dt>Z 46W</dt><dd>{num(c["z"], 2, True)}</dd></div>
        <div><dt>Δ4W</dt><dd>{num(c["d4w"], 0, True)}</dd></div>
        <div><dt>Mom 3W</dt><dd>{pct(c["mom"], 1)}</dd></div>
      </dl>
    </article>"""


def idx_card_html(c):
    idx = float(c["index"] or 0)
    z = c["z"]
    commz = c["commz"]
    ext_long = idx >= 80
    ext_short = idx <= 20
    cls = "down" if ext_long else ("up" if ext_short else "neutral")
    flags = []
    if ext_long:
        flags.append(chip("ซื้อตึง · ระวังกลับตัวลง", "down"))
    elif ext_short:
        flags.append(chip("ขายตึง · เอนเอียงเด้งขึ้น", "up"))
    if (ext_long and (commz or 0) < 0) or (ext_short and (commz or 0) > 0):
        flags.append(chip("Commercial สวน — สัญญาณกลับตัว", "warn"))
    if abs(z or 0) >= 1.5:
        flags.append(chip("Z ผิดปกติ (|Z|≥1.5)", "warn"))
    return f"""
    <article class="idx-card {cls}">
      <div class="idx-head"><div><span class="idx-sym">{esc(c['sym'])}</span> <span class="muted small">{esc(THAI.get(c['sym'], ''))}</span></div>{chip(c['status'], idx_state_cls(c))}</div>
      <div class="idx-num"><b>{idx:.0f}</b><span class="muted">/100</span><span class="idx-z">Z 46W <b>{num(z, 2, True)}</b></span></div>
      <div class="idx-gauge" role="img" aria-label="COT Index {idx:.0f} จาก 100"><i style="left:{max(1, min(99, idx)):.1f}%"></i></div>
      <div class="idx-ends"><span>0 · ขายตึง</span><span>50</span><span>ซื้อตึง · 100</span></div>
      <div class="idx-flags">{''.join(flags)}</div>
      <dl class="kv">
        <div><dt>Net NC</dt><dd>{num(c['net'], 0, True)}</dd></div>
        <div><dt>Pctl 48W</dt><dd>{num(c['pctl'], 0)}%</dd></div>
        <div><dt>Comm Z</dt><dd>{num(commz, 2, True)}</dd></div>
        <div><dt>Mom 3W</dt><dd>{pct(c['mom'], 1)}</dd></div>
        <div><dt>ΔNet 4W</dt><dd>{num(c['d4w'], 0, True)}</dd></div>
        <div><dt>ΔNet 13W</dt><dd>{num(c['d13w'], 0, True)}</dd></div>
      </dl>
    </article>"""


def plan_html(p, key):
    scen = "".join(
        f"""<tr><td><b>{esc(s["name"])}</b></td><td>{chip(s["bias"], verdict_cls(s["bias"]))}</td>
        <td>{esc(s["trigger"])}</td><td>{esc(s["invalid"])}</td><td>{esc(s["target"])}</td></tr>"""
        for s in p["scen"])
    alerts = "".join(
        f"<tr><td class='mono'>{num(a['price'], 3) if isinstance(a['price'], (int, float)) else esc(a['price'])}"
        f"</td><td>{esc(a['kind'])}</td><td>{esc(a['note'])}</td></tr>"
        for a in p["alerts"])
    rows = "".join(
        f"<tr><td>{esc(r[0])}</td><td class='mono'>{esc(r[1])}</td><td class='mono'>{esc(r[2])}</td><td class='muted'>{esc(r[3])}</td></tr>"
        for r in p["rows"] if r and r[0] and r[0] not in ("รายการ",))
    lead = esc(p["lead"])
    return f"""
    <article class="panel plan">
      <h2>{esc(p["title"])}</h2>
      <p class="lead">{lead}</p>
      <h3>Scenario + Trigger</h3>
      <div class="scroll"><table class="tbl scen">
        <thead><tr><th>Scenario</th><th>Bias</th><th>Trigger (ยืนยัน)</th><th>Invalidation</th><th>Target / หมายเหตุ</th></tr></thead>
        <tbody>{scen}</tbody></table></div>
      <details><summary>Alert levels (บน → ล่าง)</summary>
        <div class="scroll"><table class="tbl"><thead><tr><th>ราคา</th><th>ประเภท</th><th>ความหมาย</th></tr></thead>
        <tbody>{alerts}</tbody></table></div></details>
      <details><summary>COT snapshot ของแผน</summary>
        <div class="scroll"><table class="tbl"><thead><tr><th>รายการ</th><th>ค่า</th><th>Δ สัปดาห์</th><th>อ่านว่า</th></tr></thead>
        <tbody>{rows}</tbody></table></div></details>
    </article>"""


def build(d):
    cards = "".join(card_html(c, d["prices"]) for c in d["cards"])

    idx_sorted = sorted(d["cards"], key=lambda c: (0 if c["sym"] == "XAU" else (1 if c["sym"] == "NQ100" else 2)))
    idx_cards = "".join(idx_card_html(c) for c in idx_sorted)
    ext = sorted([c for c in d["cards"] if (c["index"] or 0) >= 80 or (c["index"] or 0) <= 20],
                 key=lambda c: c["index"] or 0)
    parts = []
    for c in ext:
        hi = (c["index"] or 0) >= 80
        s = f"<b>{esc(c['sym'])}</b> Index {c['index']:.0f} ({'ซื้อตึง' if hi else 'ขายตึง'})"
        if (hi and (c["commz"] or 0) < 0) or (not hi and (c["commz"] or 0) > 0):
            s += " · Commercial สวน"
        parts.append(s)
    idx_sum = ("ตึงสุดขั้ว: " + "&nbsp; ·&nbsp; ".join(parts)) if parts else ""

    lv_all = d.get("levels") or {}
    near_pct = lv_all.get("near_pct") or 0.2
    lv_pairs = lv_all.get("pairs") or {}
    hits, nears = [], []
    board_rows = []
    for b in d["board"]:
        pair = str(b["pair"]).upper()
        lv = lv_pairs.get(pair)
        zs = zone_state(b.get("px"), lv, near_pct)
        dec = 3 if pair.endswith("JPY") else 5
        px, ch = b.get("px"), b.get("px_chg")
        if px is not None:
            ccls = "up" if (ch or 0) > 0 else ("down" if (ch or 0) < 0 else "muted")
            carrow = "▲" if (ch or 0) > 0 else ("▼" if (ch or 0) < 0 else "=")
            px_html = (f'<span class="px mono">{num(px, dec)}</span>'
                       f'<div class="small {ccls}">{carrow} {pct(ch, 2)}</div>')
        else:
            px_html = '<span class="muted">—</span>'
        if zs:
            cls_map = {"hit": "hit", "near": "near", "far": "far"}
            lbl_map = {"hit": "ถึงโซน", "near": "ใกล้โซน", "far": "รอ"}
            if zs["state"] == "hit":
                sub = '<div class="small muted">ราคาอยู่ในโซน</div>'
                hits.append((pair, zs, lv))
            else:
                side_txt = "ต่ำกว่าโซน" if zs["where"] == "below" else "สูงกว่าโซน"
                sub = f'<div class="small muted">{side_txt} · ห่าง {zs["gap"]:.2f}%</div>'
                if zs["state"] == "near":
                    nears.append((pair, zs, lv))
            note = f'<div class="small muted">{esc(lv.get("note", ""))}</div>' if lv.get("note") else ""
            tf = f' <span class="muted small">{esc(lv.get("tf", ""))}</span>' if lv.get("tf") else ""
            zone_html = (f'<div class="zone mono">{num(zs["lo"], dec)}–{num(zs["hi"], dec)}'
                         f'<span class="zone-chip {cls_map[zs["state"]]}">{lbl_map[zs["state"]]}</span>{tf}</div>'
                         f'{sub}{note}')
            row_cls = f"{verdict_cls(b['verdict'])}-row" + (" hit-row" if zs["state"] == "hit" else "")
        else:
            zone_html = '<span class="muted">—</span><div class="small muted">ยังไม่ระบุโซน</div>'
            row_cls = f"{verdict_cls(b['verdict'])}-row"
        board_rows.append(
            f"""<tr class="{row_cls}">
        <td class="mono">{esc(b['rank'])}</td><td><b>{esc(b['pair'])}</b></td>
        <td>{px_html}</td>
        <td>{chip(b['verdict'], verdict_cls(b['verdict']))}</td><td>{esc(b['side'])}</td>
        <td class="zone-cell">{zone_html}</td>
        <td class="mono">{num(b['flow'], 0, True)}</td><td class="mono">{num(b['bias'], 3, True)}</td>
        <td class="mono">{num(abs(float(b['corr'])), 2) if b['corr'] is not None else "—"}</td>
        <td>{esc(b['status'])}</td><td class="muted">{esc(b['reason'])}</td></tr>""")
    board = "".join(board_rows)

    def zdec(pair):
        return 3 if pair.endswith("JPY") else 5

    zone_banner = zone_alert_html(hits, nears, bool(lv_pairs), lv_all.get("updated"), zdec, "คู่")

    az_hits, az_nears, az_rows = [], [], []
    for key, label in (("XAU", "ทองคำ"), ("NQ100", "Nasdaq")):
        q = (d.get("asset_q") or {}).get(key) or {}
        px, ch = q.get("px"), q.get("chg")
        lv = lv_pairs.get(key)
        zs = zone_state(px, lv, near_pct)
        dec = 1 if key == "NQ100" else 2
        if px is not None:
            ccls = "up" if (ch or 0) > 0 else ("down" if (ch or 0) < 0 else "muted")
            carrow = "▲" if (ch or 0) > 0 else ("▼" if (ch or 0) < 0 else "=")
            px_html = (f'<span class="px mono">{num(px, dec)}</span> '
                       f'<span class="muted small">{esc(q.get("code", ""))}</span>'
                       f'<div class="small {ccls}">{carrow} {pct(ch, 2)}</div>')
        else:
            px_html = '<span class="muted">—</span>'
        if zs:
            lbl_map = {"hit": "ถึงโซน", "near": "ใกล้โซน", "far": "รอ"}
            if zs["state"] == "hit":
                sub = '<div class="small muted">ราคาอยู่ในโซน</div>'
                az_hits.append((key, zs, lv))
            else:
                side_txt = "ต่ำกว่าโซน" if zs["where"] == "below" else "สูงกว่าโซน"
                sub = f'<div class="small muted">{side_txt} · ห่าง {zs["gap"]:.2f}%</div>'
                if zs["state"] == "near":
                    az_nears.append((key, zs, lv))
            tf = f' <span class="muted small">{esc(lv.get("tf", ""))}</span>' if lv.get("tf") else ""
            zone_html = (f'<div class="zone mono">{num(zs["lo"], dec)}–{num(zs["hi"], dec)}'
                         f'<span class="zone-chip {zs["state"]}">{lbl_map[zs["state"]]}</span>{tf}</div>{sub}')
            note_html = f'<div class="small">{esc(lv.get("note", ""))}</div>' if lv.get("note") else "—"
            row_cls = "hit-row" if zs["state"] == "hit" else ""
        else:
            zone_html = '<span class="muted">—</span><div class="small muted">ยังไม่ระบุโซน</div>'
            note_html = '<span class="muted">—</span>'
            row_cls = ""
        az_rows.append(
            f"""<tr class="{row_cls}"><td><b>{esc(label)}</b> <span class="muted small">{esc(key)}</span></td>
        <td>{px_html}</td><td class="zone-cell">{zone_html}</td><td class="small muted">{note_html}</td></tr>""")
    az_dec = lambda k: 1 if k == "NQ100" else 2  # noqa: E731
    az_banner = zone_alert_html(az_hits, az_nears, any(lv_pairs.get(k) for k in ("XAU", "NQ100")),
                                lv_all.get("updated"), az_dec, "สินทรัพย์")
    az_table = f"""<article class="panel plan plan-zones">
      <h2>โซนรอทองคำ &amp; NQ — ราคาติ๊กเกอร์ + รอที่ราคา</h2>
      {az_banner}
      <div class="scroll"><table class="tbl azone">
        <thead><tr><th>สินทรัพย์</th><th>ราคาติ๊กเกอร์</th><th>รอที่ราคา</th><th>เงื่อนไขยืนยัน / ยกเลิก</th></tr></thead>
        <tbody>{''.join(az_rows)}</tbody></table></div>
      <p class="muted small" style="margin:8px 0 0">ราคา XAU = สปอต (gold-api) · NQ = NQ=F (Yahoo) · โซนเก็บใน <span class="mono">data/pair_levels.json</span> (คีย์ XAU / NQ100) · อยู่ในโซน = กระพริบ "ถึงโซน" · ห่าง ≤ {near_pct}% = ใกล้โซน · เทียบกับราคาปิดล่าสุดตอน build</p>
    </article>"""

    fund = "".join(
        f"""<tr><td><b>{esc(f['name'])}</b></td><td class="mono">{num(f['index'], 0)}</td>
        <td class="mono">{num(f['z'], 2, True)}</td><td class="mono">{num(f['commz'], 2, True)}</td>
        <td>{esc(f['status'])}</td><td class="muted">{esc(f['advice'])}</td></tr>"""
        for f in d["fund"])

    ia = "".join(
        f"""<tr><td><b>{esc(c['sym'])}</b></td><td class="mono">{num(c['net'], 0, True)}</td>
        <td class="mono">{num(c['index'], 0)}</td><td class="mono">{num(c['z'], 2, True)}</td>
        <td class="mono">{num(c['pctl'], 0)}</td><td class="mono">{num(c['commz'], 2, True)}</td>
        <td class="mono">{num(c['d4w'], 0, True)}</td><td class="mono">{num(c['d13w'], 0, True)}</td>
        <td class="mono">{pct(c['mom'], 1)}</td><td>{esc(c['status'])}</td><td class="muted small">{esc(c['meaning'])}</td></tr>"""
        for c in d["cards"])

    corr = "".join(
        f"""<div class="corr-row"><div class="corr-name">{esc(r['label'])}<span class="muted"> · {esc(r['src'])}</span></div>
        <div class="corr-bar"><i class="{'up' if (r['value'] or 0) > 0 else 'down'}" style="width:{min(100, abs(float(r['value'] or 0)) * 100):.1f}%"></i></div>
        <div class="corr-val mono">{num(r['value'], 3, True)}</div>
        <div>{chip(r['verdict'], 'up' if r['verdict'] == 'ตามกันชัด' else ('warn' if r['verdict'] == 'ปานกลาง' else 'neutral'))}</div></div>"""
        for r in d["corr"])

    charts = "".join(
        f"""<figure class="chart"><a href="{c['file']}" target="_blank" rel="noopener">
        <img src="{c['file']}" alt="{esc(c['cap'])}" loading="lazy"></a>
        <figcaption>{esc(c['cap'])} · ปิด {esc(c['meta']['last_date'])}</figcaption></figure>"""
        for c in d["charts"])

    ew_panels = "".join(
        f"""<article class="panel ew-panel">
        <div class="ew-head"><h3>{esc(c['ew']['title'])}</h3>{chip(c['ew']['status_label'], c['ew']['status_cls'])}</div>
        <p class="ew-lead">{esc(c['ew']['headline'])}</p>
        <ul class="ew-b">{''.join(f'<li>{esc(b)}</li>' for b in c['ew']['bullets'])}</ul>
        <p class="ew-status"><b>{esc(c['ew']['status_label'])}:</b> {esc(c['ew']['status_text'])}</p>
        <p class="small muted" style="margin:0">count อัปเดต {esc(c['ew']['updated'])} โดย Qoder · บรรทัดสถานะคำนวณใหม่จากราคาล่าสุดอัตโนมัติทุกครั้งที่ build</p>
        </article>"""
        for c in d["charts"] if c.get("ew") and c["ew"].get("panel"))

    flow = "".join(
        f"""<tr><td><b>{esc(f['sym'])}</b></td><td>{chip(f['flag'], f['cls'])}</td>
        <td class="mono">{num(f['d_oi'], 0, True)} <span class="muted small">({pct(f['d_oi_pct'], 2)})</span></td>
        <td class="mono">{pct(f['chg'], 2)}</td>
        <td class="mono">{f"{f['ratio']:.2f}x" if f['ratio'] is not None else "—"} {chip(f['vlbl'], f['vcls'])}
        <div class="small muted">{vol_prev_html(f)}</div></td>
        <td class="muted">{esc(f['why'])}</td></tr>"""
        for f in d["flow"])

    qa_ok = "PASS" in str(d["qa"])
    qa_chip = chip(d["qa"], "up" if qa_ok else "warn")
    ts = d["qa_ts"]
    ts_txt = ts.strftime("%d/%m/%Y %H:%M") if isinstance(ts, datetime.datetime) else esc(ts)
    th_now = datetime.datetime.now()
    b_th = d["corr_th"]

    page = f"""<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#0b1016">
<title>COT AI Board — กระดานเทรด</title>
<link rel="stylesheet" href="styles.css">
</head>
<body>
<div class="wrap">
<header class="top">
  <div>
    <h1>COT AI <span class="dot">·</span> BOARD</h1>
    <p class="sub">COT งวด {esc(d['cot_week'] or '—')} · ราคาถึง {esc(d['daily_latest'])} · ตรวจข้อมูล {ts_txt}</p>
  </div>
  <div class="qa">{qa_chip}<span class="muted small">ตรวจล่าสุด</span></div>
</header>

<nav class="nav">
  <a href="#plans">แผน XAU/NQ</a><a href="#cotidx">COT Index &amp; Z</a><a href="#assets">11 ทรัพย์สิน</a><a href="#board">กระดานคู่</a>
  <a href="#fund">กองทุน 5</a><a href="#ia">IA เต็มตาราง</a><a href="#corr">Corr</a><a href="#charts">กราฟ EW</a><a href="#flow">Flow proxy</a>
</nav>

<p class="note">อัปเดตอัตโนมัติบน GitHub Actions — COT รายสัปดาห์ (CFTC) · ราคา/กราฟรายวัน (Yahoo) · หน้าคือภาพนิ่ง ณ รอบล่าสุด · anchor กระดาน: <b>{esc(d['anchor'])}</b> · cutoff |corr| {esc(d['cutoff'])}</p>

<section id="plans" class="grid2">
{plan_html(d['plans']['xau'], 'xau')}
{plan_html(d['plans']['nq'], 'nq')}
{az_table}
</section>

<section id="cotidx">
  <h2 class="sec">COT Index &amp; Z — มาตรวัดกองทุน (V1700 · Institutional_Analytics)</h2>
  <p class="idx-sum">{idx_sum}</p>
  <div class="idx-grid">{idx_cards}</div>
  <div class="panel" style="margin-top:10px">
    <p class="small muted" style="margin:0"><b>COT Index 46W</b> = Net ของกองทุนอยู่ตรงไหนของช่วงต่ำสุด–สูงสุด 46 สัปดาห์ (0–100): <b>≥80 = ซื้อตึงมาก</b> (เสี่ยงกลับตัวลง) · <b>≤20 = ขายตึงมาก</b> (เอนเอียงเด้งขึ้น) · 40–60 = กลาง ·
    <b>Z 46W</b> = Net ห่างค่าเฉลี่ยกี่เท่าของ SD (|Z| ≥ 1.5 = ผิดปกติเชิงสถิติ มักเห็นก่อนจุดกลับตัว) · <b>Pctl 48W</b> = เทียบค่าอดีต 48 สัปดาห์ ·
    <b>Comm Z</b> = ผู้ค้าจริง/เฮดจ์เจอร์: ถ้าอยู่คนละทางกับสเปกที่ตึงสุดขั้ว = เงินฉลาดสวน (สัญญาณกลับตัว) · <b>ΔNet 4W/13W</b> = เงิน Non-Commercial ไหลเข้า (+) / ออก (−) ·
    <b>Mom 3W</b> = Net ขยับกี่ % ของ range 46W ใน 3 สัปดาห์ (±20% ขึ้นไป = ไหลแรงผิดปกติ) · ที่มา: ชีต Institutional_Analytics ใน COT_DATA.xlsx (V1700) · ธง heuristic รายสัปดาห์แบบง่ายดูที่ส่วน Flow proxy ท้ายหน้า</p>
  </div>
</section>

<section id="assets">
  <h2 class="sec">Positioning 11 ทรัพย์สิน</h2>
  <div class="cards">{cards}</div>
</section>

<section id="board">
  <h2 class="sec">กระดานเลือกคู่เทรด TOP 10</h2>
  {zone_banner}
  <div class="scroll"><table class="tbl board">
    <thead><tr><th>#</th><th>Pair</th><th>ราคาติ๊กเกอร์</th><th>Verdict</th><th>ทิศ</th><th>รอที่ราคา</th><th>Flow 1W</th><th>%Bias</th><th>|Corr|</th><th>สถานะ</th><th>เหตุผล</th></tr></thead>
    <tbody>{board}</tbody></table></div>
  <p class="muted small">ราคาติ๊กเกอร์ = ปิดล่าสุดจาก Yahoo (คู่ <span class="mono">=X</span> · ถ้าดึงไม่ได้ใช้ cross จาก <span class="mono">daily_close.csv</span>) · รอที่ราคา = โซนราคาที่ Qoder อ่านกราฟแล้วบันทึกใน <span class="mono">data/pair_levels.json</span> (อยู่ห่างจากโซน ≤ {near_pct}% = ใกล้โซน · ไฟกระพริบ = ราคาอยู่ในโซน) — สถานะเทียบกับราคาล่าสุดตอน build</p>
  <p class="muted small">{esc(d['guard'])}</p>
</section>

<section id="fund">
  <h2 class="sec">กองทุนพูดอะไร — 5 อันดับ</h2>
  <div class="scroll"><table class="tbl">
    <thead><tr><th>สินทรัพย์</th><th>Index 46W</th><th>Z 46W</th><th>Comm Z</th><th>สถานะ</th><th>คำแนะนำ</th></tr></thead>
    <tbody>{fund}</tbody></table></div>
</section>

<section id="ia">
  <h2 class="sec">Institutional Analytics — เต็มตาราง</h2>
  <div class="scroll"><table class="tbl ia">
    <thead><tr><th>สินทรัพย์</th><th>Net NC</th><th>Index</th><th>Z</th><th>Pctl</th><th>Comm Z</th><th>Δ4W</th><th>Δ13W</th><th>Mom 3W</th><th>สถานะ</th><th>อ่านความหมาย</th></tr></thead>
    <tbody>{ia}</tbody></table></div>
</section>

<section id="corr">
  <h2 class="sec">XAU × NQ100 — ไปด้วยกันไหม</h2>
  <div class="panel">
    <div class="corr-list">{corr}</div>
    <p class="verdict-box">{esc(d['corr_summary'])}</p>
    <p class="muted small">เกณฑ์: |r| ≥ {esc(b_th[0])} ใช้ยืนยัน · &lt; {esc(b_th[1])} แยกทาง · Δ20D−46W ≥ {esc(b_th[2])} = regime ชั่วคราว · Correlation ไม่บอก lead-lag</p>
  </div>
</section>

<section id="charts">
  <h2 class="sec">กราฟ Elliott Wave (count โดย Qoder + แท่งเทียนอัตโนมัติ)</h2>
  <div class="ew-list">{ew_panels}</div>
  <div class="charts">{charts}</div>
  <p class="muted small">แท่งเทียน/ราคาอัปเดตอัตโนมัติจาก Yahoo ทุกวัน · ป้ายเวฟ โซนเป้า และเส้นทริกเกอร์ = count ที่ Qoder ตรวจด้วยตา เก็บใน <span class="mono">data/ew_count.json</span> (อัปเดตเมื่อโครงสร้างเปลี่ยน) · บรรทัดสถานะคำนวณใหม่จากราคาล่าสุดอัตโนมัติ · กราฟที่ไม่มี count แสดง ZigZag+Fib อัตโนมัติ · ทองคำแสดงเป็นสปอต (ฟิวเจอร์ส – basis)</p>
</section>

<section id="flow">
  <h2 class="sec">Flow proxy — เงินเข้า/ออก 4 สินทรัพย์ (ตัวเสริม · heuristic สั้น ๆ)</h2>
  <p class="muted small" style="margin:0 0 8px">ธงด้านล่างเป็นกฎเร็ว ๆ จาก OI + ราคารายสัปดาห์ (ไม่ใช่ตัวชี้วัดหลัก) — ตัววัดกองทุนจริงดูที่ <a href="#cotidx">COT Index &amp; Z</a> ด้านบน</p>
  <div class="scroll"><table class="tbl flow">
    <thead><tr><th>สินทรัพย์</th><th>Flow สัปดาห์</th><th>ΔOI (สัปดาห์)</th><th>ราคา 1W</th><th>Volume / เฉลี่ย 20D</th><th>อ่านว่า</th></tr></thead>
    <tbody>{flow}</tbody></table></div>
  <div class="panel" style="margin-top:10px">
    <p class="small" style="margin:0 0 6px"><b>วิธีอ่าน Volume</b> — ratio = volume วันล่าสุด ÷ เฉลี่ย 20 วัน:
    <b>≥ 1.2x = หนุน</b> (นับว่ายืนยันแรง) · 0.8–1.2x = ปกติ · <b>&lt; 0.8x = เบา</b> (การขึ้น/ลงยังไม่น่าเชื่อถือ)<br>
    บรรทัดล่าง = volume ล่าสุดเทียบวันก่อนหน้า (<span class="up">▲ เพิ่ม</span> / <span class="down">▼ ลด</span>) — ดูว่า volume กำลังโตขึ้นหรือหดลง</p>
    <p class="small muted" style="margin:0 0 6px"><b>ธงเงินflow</b> — ราคา↑+OI↑ = เงินใหม่เข้า · ราคา↑+OI↓ = short covering · ราคา↓+OI↑ = เงินใหม่ short · ราคา↓+OI↓ = long liquidation</p>
    <p class="small muted" style="margin:0">OI/Net NC = รายสัปดาห์ (CFTC วันอังคาร ออกศุกร์) · Volume รายวัน = ETF proxy (Yahoo): GLD ทอง · QQQ NQ · USO น้ำมัน · FXE EUR (volume ฟิวเจอร์บน Yahoo มาช้าและคัดลอกค่าเก่า) · ไม่ใช่ realtime — บอกสถานะ "หลังตลาดปิด" เท่านั้น</p>
  </div>
</section>

<footer>
  <p>ข้อมูล COT จาก CFTC · ราคา/กราฟจาก Yahoo · สร้างด้วย COT AI ({th_now.strftime('%d/%m/%Y %H:%M')})</p>
  <p class="muted">เพื่อการศึกษา ไม่ใช่คำแนะนำการลงทุน · ตัวเลขเป็น snapshot ไม่ใช่ราคาสด</p>
</footer>
</div>
</body>
</html>"""
    return page


CSS = """
:root{
  --site-bg:#0b1016; --site-fg:#d7e1ef; --site-accent:#d4a94e; --site-on-accent:#0b1016;
  --site-surface:#0e141c; --site-muted:#8fa3bb; --site-border:#1d2836;
  --site-font:"Leelawadee UI","Noto Sans Thai","IBM Plex Sans Thai",Tahoma,system-ui,sans-serif;
  --site-radius:14px;
  --up:#2ea36b; --down:#e5534b; --gold:#d4a94e; --blue:#5aa7d8;
}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--site-bg);color:var(--site-fg);font-family:var(--site-font);
  font-size:calc(15px*var(--site-type,1));line-height:1.55}
a{color:var(--blue);text-decoration:none}
.wrap{max-width:1180px;margin:0 auto;padding:calc(18px*var(--site-space,1)) calc(16px*var(--site-space,1)) 48px}
h1{font-size:calc(24px*var(--site-type,1));margin:0 0 2px}
h2{font-size:calc(18px*var(--site-type,1));margin:0 0 calc(10px*var(--site-space,1))}
h3{font-size:calc(13px*var(--site-type,1));margin:14px 0 6px;color:var(--site-muted);text-transform:uppercase;letter-spacing:.04em}
.dot{color:var(--gold)}
.sub{margin:0;color:var(--site-muted);font-size:calc(12.5px*var(--site-type,1))}
.top{display:flex;justify-content:space-between;gap:12px;align-items:flex-start;flex-wrap:wrap;margin-bottom:calc(12px*var(--site-space,1))}
.qa{display:flex;flex-direction:column;align-items:flex-end;gap:4px}
.nav{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 calc(12px*var(--site-space,1));font-size:calc(12.5px*var(--site-type,1))}
.nav a{background:var(--site-surface);border:1px solid var(--site-border);border-radius:999px;padding:4px 11px;color:var(--site-fg);transition:border-color calc(180ms*var(--site-motion,1))}
.nav a:hover{border-color:var(--site-accent)}
.note{background:var(--site-surface);border:1px solid var(--site-border);border-left:3px solid var(--site-accent);
  border-radius:var(--site-radius);padding:10px 12px;font-size:calc(12.5px*var(--site-type,1));color:var(--site-muted);margin:0 0 calc(18px*var(--site-space,1))}
section{margin:0 0 calc(26px*var(--site-space,1))}
.sec{margin-top:calc(26px*var(--site-space,1))}
.panel{background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);
  padding:calc(14px*var(--site-space,1))}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.grid2>*{min-width:0}
@media(max-width:900px){.grid2{grid-template-columns:1fr}}
.plan h2{color:var(--gold);font-size:calc(16px*var(--site-type,1))}
.plan-zones{grid-column:1/-1}
.tbl.azone{min-width:760px}
.tbl.azone .zone-cell{min-width:180px}
.plan .lead{margin:0 0 6px;font-size:calc(13px*var(--site-type,1));color:var(--site-fg);background:#101822;border:1px solid var(--site-border);border-radius:8px;padding:8px 10px}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:10px}
.card{background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);padding:12px}
.card-top{display:flex;justify-content:space-between;align-items:flex-start;gap:6px}
.sym{font-weight:700;font-size:calc(15px*var(--site-type,1))}
.card .sub{font-size:calc(11.5px*var(--site-type,1));color:var(--site-muted)}
.price{font-size:calc(20px*var(--site-type,1));font-weight:700;margin-top:8px;font-variant-numeric:tabular-nums}
.code{font-size:calc(11px*var(--site-type,1));color:var(--site-muted);font-weight:400}
.chg{font-size:calc(12px*var(--site-type,1));margin-bottom:10px;font-variant-numeric:tabular-nums}
.chg.up{color:var(--up)} .chg.down{color:var(--down)}
.muted{color:var(--site-muted)} .small{font-size:calc(11.5px*var(--site-type,1))}
.meter-label{display:flex;justify-content:space-between;font-size:calc(11px*var(--site-type,1));color:var(--site-muted)}
.meter-bar{height:6px;background:#101a25;border:1px solid var(--site-border);border-radius:999px;overflow:hidden;margin:3px 0 8px}
.meter-bar i{display:block;height:100%;background:linear-gradient(90deg,var(--gold),#e08a3c)}
.kv{display:grid;grid-template-columns:1fr 1fr;gap:2px 10px;margin:0;font-size:calc(11.5px*var(--site-type,1))}
.kv div{display:flex;justify-content:space-between;border-bottom:1px dashed #16202c;padding:2px 0}
.kv dt{color:var(--site-muted);margin:0} .kv dd{margin:0;font-variant-numeric:tabular-nums}
.idx-sum{background:#101822;border:1px solid var(--site-border);border-left:3px solid var(--site-accent);border-radius:8px;padding:8px 10px;margin:0 0 10px;font-size:calc(12.5px*var(--site-type,1))}
.idx-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:10px}
.idx-card{background:var(--site-surface);border:1px solid var(--site-border);border-top:3px solid var(--site-border);border-radius:var(--site-radius);padding:12px}
.idx-card.up{border-top-color:var(--up)}
.idx-card.down{border-top-color:var(--down)}
.idx-head{display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:4px}
.idx-sym{font-weight:700;font-size:calc(15px*var(--site-type,1))}
.idx-num{display:flex;align-items:baseline;gap:4px;font-variant-numeric:tabular-nums}
.idx-num>b{font-size:calc(28px*var(--site-type,1));line-height:1.1}
.idx-z{margin-left:auto;font-size:calc(12.5px*var(--site-type,1));color:var(--site-muted)}
.idx-z b{color:var(--site-fg)}
.idx-gauge{position:relative;height:10px;border-radius:999px;border:1px solid var(--site-border);margin:8px 0 2px;
  background:linear-gradient(90deg,rgba(46,163,107,.55) 0 20%,#141d29 20% 80%,rgba(229,83,75,.55) 80% 100%)}
.idx-gauge i{position:absolute;top:-4px;width:4px;height:16px;border-radius:2px;background:#fff;box-shadow:0 0 0 1px #0b1016;transform:translateX(-50%)}
.idx-ends{display:flex;justify-content:space-between;font-size:calc(10px*var(--site-type,1));color:var(--site-muted);margin-bottom:8px}
.idx-flags{display:flex;gap:6px;flex-wrap:wrap;margin:0 0 6px}
.idx-flags:empty{display:none}
.chip{display:inline-block;font-size:calc(10.5px*var(--site-type,1));border-radius:999px;padding:2px 8px;border:1px solid var(--site-border);white-space:nowrap}
.chip.up{color:#d2f5e2;background:#0f2c1f;border-color:#2a6347}
.chip.down{color:#ffd7d3;background:#3a1512;border-color:#7d2a24}
.chip.warn{color:#ffe9b8;background:#382a09;border-color:#7d6120}
.chip.neutral{color:var(--site-muted);background:#121b26}
.scroll{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--site-border);border-radius:10px}
.tbl{border-collapse:collapse;width:100%;min-width:640px;font-size:calc(12.5px*var(--site-type,1))}
.tbl th{position:sticky;top:0;background:#101821;color:var(--site-muted);text-align:left;font-weight:600;
  padding:7px 9px;border-bottom:1px solid var(--site-border);white-space:nowrap;z-index:1}
.tbl td{padding:7px 9px;border-bottom:1px solid #131d28;vertical-align:top}
.tbl tr:last-child td{border-bottom:none}
.tbl.tbl tbody tr:hover{background:#101821}
.tbl.board{min-width:1120px}
.tbl.board td:nth-child(5){white-space:nowrap}
.tbl.board .zone-cell{min-width:190px}
.px{font-size:calc(13.5px*var(--site-type,1));font-weight:700}
.zone{white-space:nowrap;font-weight:700}
.zone-chip{display:inline-block;font-size:calc(10.5px*var(--site-type,1));border-radius:999px;padding:1px 7px;margin-left:5px;white-space:nowrap;font-family:var(--site-font);font-weight:400;vertical-align:1px}
.zone-chip.hit{color:#0b1016;background:var(--gold);border:1px solid var(--gold);animation:zblink .8s steps(2,end) infinite}
.zone-chip.near{color:#ffe9b8;background:#382a09;border:1px solid #7d6120;animation:zblink 1.6s steps(2,end) infinite}
.zone-chip.far{color:var(--site-muted);background:#121b26;border:1px solid var(--site-border)}
@keyframes zblink{0%,100%{opacity:1}50%{opacity:.25}}
@keyframes zpulse{0%,100%{opacity:1}50%{opacity:.55}}
.zone-alert{border:1px solid var(--site-border);border-radius:10px;padding:9px 12px;margin:0 0 10px;font-size:calc(13px*var(--site-type,1));background:#101822}
.zone-alert.hit{border-color:var(--gold);background:#2a2110;color:#ffe9b8;animation:zpulse 1s ease-in-out infinite}
.zone-alert.near{border-color:#7d6120;background:#1c1710;color:#ffe9b8}
.zone-alert.far{color:var(--site-muted)}
.hit-row td{background:rgba(212,169,78,.07)}
@media(prefers-reduced-motion:reduce){.zone-chip.hit,.zone-chip.near,.zone-alert.hit{animation:none}}
.tbl.ia{min-width:1080px}
.tbl.flow{min-width:680px}
.tbl.flow td:last-child{min-width:210px}
.mono{font-family:ui-monospace,"Cascadia Mono",Consolas,monospace;font-variant-numeric:tabular-nums;white-space:nowrap}
.up-row td:first-child{box-shadow:inset 3px 0 0 var(--up)}
.down-row td:first-child{box-shadow:inset 3px 0 0 var(--down)}
.warn-row td:first-child{box-shadow:inset 3px 0 0 #c99a2e}
details{margin-top:10px;border-top:1px solid var(--site-border);padding-top:8px}
summary{cursor:pointer;color:var(--blue);font-size:calc(12.5px*var(--site-type,1));margin-bottom:6px}
.corr-list{display:grid;gap:6px}
.corr-row{display:grid;grid-template-columns:200px 1fr 64px 96px;gap:8px;align-items:center;font-size:calc(12.5px*var(--site-type,1))}
@media(max-width:720px){.corr-row{grid-template-columns:130px 1fr 58px;grid-auto-rows:auto}.corr-row .chip{grid-column:3}}
.corr-bar{height:8px;background:#101a25;border:1px solid var(--site-border);border-radius:999px;overflow:hidden}
.corr-bar i{display:block;height:100%}
.corr-bar i.up{background:var(--up)} .corr-bar i.down{background:var(--down)}
.corr-val{text-align:right}
.verdict-box{background:#1a1710;border:1px solid #4d3f1d;border-radius:8px;padding:9px 11px;margin:12px 0 6px;font-weight:600;font-size:calc(13px*var(--site-type,1))}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:12px}
@media(max-width:900px){.charts{grid-template-columns:1fr}}
.ew-list{display:grid;gap:12px;margin-bottom:12px}
.ew-head{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap}
.ew-head h3{margin:0;font-size:calc(15px*var(--site-type,1));color:var(--gold);text-transform:none;letter-spacing:0}
.ew-lead{margin:8px 0;font-size:calc(13px*var(--site-type,1));color:var(--site-fg);background:#101822;border:1px solid var(--site-border);border-radius:8px;padding:8px 10px}
.ew-b{margin:0 0 8px;padding-left:18px;font-size:calc(12.5px*var(--site-type,1))}
.ew-b li{margin:3px 0}
.ew-status{background:#101821;border:1px solid var(--site-border);border-left:3px solid var(--site-accent);border-radius:8px;padding:8px 10px;margin:0 0 6px;font-size:calc(12.5px*var(--site-type,1))}
.chart{margin:0;background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);overflow:hidden}
.chart img{display:block;width:100%;height:auto}
.chart figcaption{padding:8px 10px;font-size:calc(12px*var(--site-type,1));color:var(--site-muted);border-top:1px solid var(--site-border)}
footer{margin-top:30px;padding-top:14px;border-top:1px solid var(--site-border);font-size:calc(11.5px*var(--site-type,1));color:var(--site-muted)}
footer p{margin:2px 0}
"""


if __name__ == "__main__":
    DIST.mkdir(parents=True, exist_ok=True)
    data = load()
    apply_pair_quotes(data)
    apply_asset_quotes(data)
    data["charts"] = render_charts()
    (DIST / "styles.css").write_text(CSS, encoding="utf-8")
    (DIST / "index.html").write_text(build(data), encoding="utf-8")
    print("built:", DIST / "index.html")
