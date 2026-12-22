# -*- coding: utf-8 -*-
"""Build static COT board site (public/index.html + charts) from repo data."""
import csv
import datetime
import html
import json
import sys
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
DIST = ROOT / "public"
CHARTS = DIST / "charts"
WB = ROOT / "data" / "COT_DATA.xlsx"
CSV = ROOT / "data" / "daily_close.csv"
PAXG_CSV = ROOT / "data" / "paxg_cvd.csv"
EUR_CSV = ROOT / "data" / "eur_cvd.csv"
TH_MON = ["", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
THAI = {"USD": "ดอลลาร์", "EUR": "ยูโร", "GBP": "ปอนด์", "CAD": "แคนาดา", "AUD": "ออสซี่",
        "NZD": "นิวซีแลนด์", "CHF": "ฟรังค์", "JPY": "เยน", "XAU": "ทองคำ", "NQ100": "แนสแดก", "Oil": "น้ำมัน"}
PRICE_MAP = {"USD": ("DXY", "USD"), "EUR": ("EURUSD", "EURUSD"), "GBP": ("GBPUSD", "GBPUSD"),
             "CAD": ("USDCAD", "USDCAD"), "AUD": ("AUDUSD", "AUDUSD"), "NZD": ("NZDUSD", "NZDUSD"),
             "CHF": ("USDCHF", "USDCHF"), "JPY": ("USDJPY", "USDJPY"),
             "XAU": ("GC=F", "XAU"), "NQ100": ("^NDX", "NQ100"), "Oil": ("CL=F", "Oil")}
FX = ("USD", "EUR", "GBP", "CAD", "AUD", "NZD", "CHF", "JPY")
ASSET_SHEETS = FX + ("XAU", "NQ100", "Oil")
USD_MAJORS = ("EURUSD", "GBPUSD", "AUDUSD", "NZDUSD", "USDJPY", "USDCHF", "USDCAD")
MAJOR_TABLE = USD_MAJORS + ("XAUUSD", "NQ100", "OIL", "SP500")
CFTC_URL = "https://publicreporting.cftc.gov/resource/6dca-aqww.json"
SP500_MKT = "E-MINI S&P 500 - CHICAGO MERCANTILE EXCHANGE"
TH_TZ = datetime.timezone(datetime.timedelta(hours=7))
TRIGGER_URL = "https://divine-firefly-982ccot-trigger.touchourdesign.workers.dev/"

UPDATE_JS = """(function () {
  var TRIGGER = "__TRIGGER_URL__";
  var btn = document.getElementById("updBtn");
  var msg = document.getElementById("updMsg");
  if (!btn || !msg) return;
  var meta = document.querySelector('meta[name="build"]');
  var cur = meta ? meta.getAttribute("content") : "";
  function say(t, cls) { msg.textContent = t; msg.className = "upd-msg" + (cls ? " " + cls : ""); }
  function fetchBuild(cb) {
    fetch("index.html?cb=" + Date.now(), { cache: "no-store" })
      .then(function (r) { return r.text(); })
      .then(function (t) {
        var m = t.match(/<meta name="build" content="([^"]*)"/);
        cb(m ? m[1] : "");
      })
      .catch(function () { cb(""); });
  }
  function poll(start) {
    fetchBuild(function (b) {
      if (b && b !== cur) {
        say("มี build ใหม่ - กำลังโหลด...", "ok");
        location.href = location.pathname + "?u=" + Date.now();
        return;
      }
      if (Date.now() - start > 540000) {
        btn.disabled = false;
        btn.classList.remove("busy");
        say("ยังไม่เสร็จ - รออีกสักครู่แล้วกดใหม่", "warn");
        return;
      }
      setTimeout(function () { poll(start); }, 8000);
    });
  }
  btn.addEventListener("click", function () {
    if (btn.disabled) return;
    if (!TRIGGER) { say("ยังไม่ได้ตั้งค่า Worker", "warn"); return; }
    btn.disabled = true;
    btn.classList.add("busy");
    say("กำลังสั่ง build...", "");
    fetch(TRIGGER, { method: "POST" })
      .then(function (r) { return r.json().catch(function () { return { ok: false }; }); })
      .then(function (j) {
        if (j.ok) { say("ส่งคำสั่งแล้ว - รอ build ~1-2 นาที", "ok"); poll(Date.now()); }
        else if (j.error === "cooldown") { say("เพิ่งสั่งไป - รอ build ~1-2 นาที", "ok"); poll(Date.now()); }
        else {
          btn.disabled = false; btn.classList.remove("busy");
          say("สั่งไม่สำเร็จ (" + (j.error || "error") + ")", "warn");
        }
      })
      .catch(function () {
        btn.disabled = false; btn.classList.remove("busy");
        say("เชื่อมต่อไม่ได้", "warn");
      });
  });
})();"""


def th_date(d):
    return f"{d.day} {TH_MON[d.month]} {d.year + 543}"


def th_dt(iso):
    try:
        t = datetime.datetime.fromisoformat(str(iso).replace("Z", "+00:00"))
        t = t.astimezone(TH_TZ)
        return f"{t.day}/{t.month}/{t.year + 543} {t.strftime('%H:%M')} น."
    except Exception:
        return ""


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


def fetch_cftc_sp500():
    """Latest 2 weekly legacy COT rows (E-mini S&P 500): date, OI, NC net."""
    q = {"$where": f"market_and_exchange_names='{SP500_MKT}'",
         "$select": ("report_date_as_yyyy_mm_dd,open_interest_all,"
                     "noncomm_positions_long_all,noncomm_positions_short_all"),
         "$order": "report_date_as_yyyy_mm_dd DESC", "$limit": 2}
    req = urllib.request.Request(CFTC_URL + "?" + urllib.parse.urlencode(q),
                                 headers={"User-Agent": "Mozilla/5.0"})
    data = json.load(urllib.request.urlopen(req, timeout=30))
    out = []
    for r in data:
        out.append(dict(date=r["report_date_as_yyyy_mm_dd"][:10],
                        oi=float(r["open_interest_all"]),
                        net=float(r["noncomm_positions_long_all"]) - float(r["noncomm_positions_short_all"])))
    return out


def fetch_yahoo_daily(sym, rng="2y"):
    url = ("https://query1.finance.yahoo.com/v8/finance/chart/"
           f"{urllib.parse.quote(sym)}?interval=1d&range={rng}")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    res = json.load(urllib.request.urlopen(req, timeout=40))["chart"]["result"][0]
    q = res["indicators"]["quote"][0]
    out = {}
    for i, t in enumerate(res["timestamp"]):
        c = q["close"][i]
        if c is not None:
            out[datetime.datetime.fromtimestamp(t, datetime.timezone.utc).date()] = float(c)
    return out


def sp500_corr(anchor, weeks, pxmap, n=46):
    """46 weekly returns of ES=F vs anchor, aligned on COT report dates."""
    def close_on(d):
        for k in range(6):
            dd = d - datetime.timedelta(days=k)
            if dd in pxmap:
                return pxmap[dd]
        return None
    ser = []
    for row in weeks:
        rd = row.get("Report_Date")
        if isinstance(rd, datetime.datetime):
            rd = rd.date()
        if not isinstance(rd, datetime.date):
            continue
        a = pair_quote(anchor, row)
        c = close_on(rd)
        if a and c:
            ser.append((rd, c, a))
    ser = ser[:n + 1]
    if len(ser) < 31:
        return None
    ser.reverse()
    return corr(rets([c for _, c, _ in ser], n), rets([a for _, _, a in ser], n))


def apply_pair_quotes(d):
    pairs = []
    for b in d.get("all_pairs", []):
        p = str(b["pair"]).upper()
        if len(p) == 6 and p[:3] in FX and p[3:] in FX and p not in pairs:
            pairs.append(p)
    if not pairs:
        return
    quotes = {}
    with ThreadPoolExecutor(max_workers=8) as ex:
        for p, (px, prev) in zip(pairs, ex.map(fetch_pair_quote, pairs)):
            quotes[p] = (px, prev)
    for b in d["all_pairs"]:
        px, prev = quotes.get(str(b["pair"]).upper(), (None, None))
        if px:
            b["px"] = px
            b["px_chg"] = ((px / prev - 1) * 100) if prev else None
            b["px_src"] = "yahoo"
        elif b.get("px") is not None:
            b["px_src"] = "cross"


def apply_asset_quotes(d):
    q = {}
    fut, pfut = fetch_yahoo_last("GC=F")
    if fut:
        spot, ts = None, None
        try:
            req = urllib.request.Request("https://api.gold-api.com/price/XAU",
                                         headers={"User-Agent": "Mozilla/5.0"})
            raw = json.load(urllib.request.urlopen(req, timeout=20))
            spot = float(raw["price"])
            ts = raw.get("updatedAt") or raw.get("updated_at")
        except Exception as e:
            print("spot fail", e)
        if spot and spot > 0 and abs(fut - spot) < 0.05 * fut:
            basis = fut - spot
            prev = (pfut - basis) if pfut else None
            q["XAU"] = dict(px=spot, chg=((spot / prev - 1) * 100) if prev else None,
                            code="สปอต", fut=fut, pfut=pfut, basis=basis, ts=ts)
        else:
            q["XAU"] = dict(px=fut, chg=((fut / pfut - 1) * 100) if pfut else None,
                            code="GC=F", fut=fut)
    nq, pnq = fetch_yahoo_last("NQ=F")
    if nq:
        q["NQ100"] = dict(px=nq, chg=((nq / pnq - 1) * 100) if pnq else None, code="NQ=F")
    for key in ("XAU", "NQ100"):
        if key not in q:
            p = d["prices"].get(key) or {}
            q[key] = dict(px=p.get("price"), chg=p.get("chg"), code=p.get("code", ""))
    d["asset_q"] = q


def fill_board_prices(d):
    aq = d.get("asset_q") or {}
    for b in d["all_pairs"]:
        if b.get("px") is not None:
            continue
        pair = str(b["pair"]).upper()
        if pair == "XAUUSD":
            src = aq.get("XAU") or {}
        elif pair == "NQ100":
            src = aq.get("NQ100") or {}
        elif pair == "OIL":
            src = d["prices"].get("Oil") or {}
        else:
            src = {}
        b["px"] = src.get("px", src.get("price"))
        b["px_chg"] = src.get("chg")


def apply_basis_to_flow(d):
    aq = (d.get("asset_q") or {}).get("XAU") or {}
    if aq.get("basis"):
        d["xau_basis"] = aq["basis"]
        for f in d.get("flow", []):
            if f["sym"] == "XAU" and f.get("p2") is not None:
                f["px_spot"] = f["p2"] - aq["basis"]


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
TH_OI, TH_PX = 0.5, 0.4
PAIR_VOL = {"EURUSD": "VOL_EUR", "GBPUSD": "VOL_GBP", "AUDUSD": "VOL_AUD",
            "USDJPY": "VOL_JPY", "USDCHF": "VOL_CHF", "USDCAD": "VOL_CAD"}


def vol_ratio(vols):
    ratio = None
    if len(vols) >= 6:
        base = vols[-21:-1]
        ratio = vols[-1] / (sum(base) / len(base)) if sum(base) else None
        if ratio is not None:
            ratio = round(ratio, 2)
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
    return ratio, vlbl, vcls, v_last, v_prev, v_chg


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
        ratio, vlbl, vcls, v_last, v_prev, v_chg = vol_ratio(vols)
        d_oi_pct = ((oi2 / oi3 - 1) * 100) if (oi2 and oi3) else None
        chg = ((p2 / p3 - 1) * 100) if (p2 and p3) else None
        up = chg is not None and chg > 0
        oi_up = d_oi_pct is not None and d_oi_pct > 0
        weak = (d_oi_pct is None or chg is None
                or abs(d_oi_pct) < TH_OI or abs(chg) < TH_PX)
        if weak:
            flag, cls = "ไม่ชัด/ทรงตัว", "neutral"
            why = (f"ΔOI หรือราคาเปลี่ยนน้อย (เกณฑ์ |ΔOI| ≥ {TH_OI}% และ |ราคา| ≥ {TH_PX}%)"
                   " — ยังไม่ชัดว่าเงินใหม่เข้า/ออก")
        elif up and oi_up:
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
            d_oi_pct=d_oi_pct, d_nc=nc2 - nc3, chg=chg, p2=p2, p3=p3,
            ratio=ratio, vlbl=vlbl, vcls=vcls,
            v_last=v_last, v_prev=v_prev, v_chg=v_chg,
        ))
    return out


def flow_pairs_stats(dnet, hist, rows):
    """USD majors: weekly fund-flow push = dNet(base) - dNet(quote), price 1W."""
    out = []
    if len(rows) < 6:
        return out
    for pair in USD_MAJORS:
        base, quote = pair[:3], pair[3:]
        fb, fq = dnet.get(base), dnet.get(quote)
        flow = (fb - fq) if (fb is not None and fq is not None) else None
        oi_b = (hist.get(base) or [{}])[0].get("oi")
        oi_q = (hist.get(quote) or [{}])[0].get("oi")
        pair_oi = (oi_b + oi_q) if (oi_b and oi_q) else None
        flow_pct = (flow / pair_oi * 100) if (flow is not None and pair_oi) else None
        p2, p5 = pair_quote(pair, rows[-1]), pair_quote(pair, rows[-6])
        chg = ((p2 / p5 - 1) * 100) if (p2 and p5) else None
        weak = flow is None or chg is None or flow_pct is None or abs(flow_pct) < TH_OI
        if weak:
            flag, cls = "ไม่ชัด/ทรงตัว", "neutral"
            why = (f"Flow เปลี่ยนน้อย (เกณฑ์ |Flow| ≥ {TH_OI}% ของ OI สองขารวม) "
                   "— ยังไม่ชัดว่าเงินเข้า/ออก")
        elif chg > 0 and flow > 0:
            flag, cls = f"เงินเข้า {base}", "up"
            why = f"ราคาขึ้น + long {base} เทียบ {quote} เพิ่ม — เงินใหม่หนุนขึ้น"
        elif chg > 0:
            flag, cls = "Short covering", "warn"
            why = f"ราคาขึ้น แต่ long {base} เทียบ {quote} ลด — ปิด short ดันราคา ไม่ใช่เงินใหม่"
        elif flow > 0:
            flag, cls = f"long {base} รับของ", "warn"
            why = f"ราคาลง แต่ long {base} เทียบ {quote} เพิ่ม — มีคนรับของ (สวนทาง)"
        else:
            flag, cls = f"เงินออก {base}", "down"
            why = f"ราคาลง + long {base} เทียบ {quote} ลด — เงินออก/กดลง"
        vcol = PAIR_VOL.get(pair)
        vols = [r.get(vcol) for r in rows if r.get(vcol)] if vcol else []
        ratio, vlbl, vcls, v_last, v_prev, v_chg = vol_ratio(vols)
        out.append(dict(pair=pair, base=base, quote=quote, flow=flow, flow_pct=flow_pct,
                        fb=fb, fq=fq, px=p2, prev1w=p5, chg=chg, flag=flag, cls=cls, why=why,
                        has_vol=bool(vcol), ratio=ratio, vlbl=vlbl, vcls=vcls,
                        v_last=v_last, v_prev=v_prev, v_chg=v_chg))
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


def compute_board(w, hist, weeks, anchor, cutoff, extras=None):
    """Recompute board in Python (flow push / bias / corr vs anchor / verdict)."""

    def bias_of(sym):
        h = hist.get(sym) or []
        return (h[0]["net"] / h[0]["oi"]) if h and h[0]["oi"] else None

    def dnet_of(sym):
        h = hist.get(sym) or []
        return (h[0]["net"] - h[1]["net"]) if len(h) >= 2 else None

    def judge(pair, flow, bias, cc):
        if pair == anchor:
            verdict = "ANCHOR"
        elif cc is not None and cc >= cutoff:
            verdict = "AVOID"
        elif flow is not None and flow > 0 and bias is not None and bias > 0:
            verdict = "TRADE LONG"
        elif flow is not None and flow < 0 and bias is not None and bias < 0:
            verdict = "TRADE SHORT"
        elif bias is None and flow is not None and flow > 0:
            verdict = "LONG (flow)"
        elif bias is None and flow is not None and flow < 0:
            verdict = "SHORT (flow)"
        else:
            verdict = "WAIT"
        if verdict == "ANCHOR":
            reason = "ไม้หลัก (anchor) — ใช้เป็นตัวเทียบ |corr|"
        elif verdict == "AVOID":
            reason = f"corr {cc:.2f} ≥ {cutoff:.2f} — ทับ/สวน anchor"
        elif verdict in ("TRADE LONG", "TRADE SHORT"):
            reason = "flow + bias ทางเดียวกัน — รอ trigger ราคา"
        elif verdict in ("LONG (flow)", "SHORT (flow)"):
            reason = "flow เดี่ยว (ไม่มี bias) — ยืนยันด้วยกราฟ"
        elif flow is not None and bias is not None:
            reason = "flow ขัด bias — รอให้ตรงกัน"
        else:
            reason = "ข้อมูลไม่พอ — รองวดถัดไป"
        side = "↑ LONG" if "LONG" in verdict else ("↓ SHORT" if "SHORT" in verdict else "—")
        return dict(pair=pair, flow=flow, bias=bias, corr=cc, verdict=verdict,
                    side=side, reason=reason, score=None)

    def leg(ccy, row):
        ccy = str(ccy or "")
        if ccy == "USD":
            return 1.0
        if ccy in ("XAU", "NQ100", "Oil"):
            return row.get(ccy)
        if ccy in ("EUR", "GBP", "AUD", "NZD"):
            return row.get(ccy + "USD")
        if ccy in ("CAD", "CHF", "JPY"):
            v = row.get("USD" + ccy)
            return (1.0 / v) if v else None
        return None

    def closes(base, quote, n=46):
        out = []
        for row in weeks:
            a = leg(base, row)
            b = leg(quote, row) if quote else 1.0
            if a and b:
                out.append((row.get("Report_Date"), a / b))
            if len(out) >= n:
                break
        return out

    def wret(vals):
        return [vals[i] / vals[i - 1] - 1 for i in range(1, len(vals))]

    a_base, a_quote = anchor[:3], anchor[3:]
    anc_map = dict(closes(a_base, a_quote))
    ps = w["Pairs_28_Plus_Core"]
    rows = []
    for r in range(6, 37):
        name = ps.cell(r, 1).value
        if not name:
            continue
        pair = str(name).upper()
        base = str(ps.cell(r, 3).value or "")
        qv = ps.cell(r, 4).value
        quote = str(qv) if qv not in (None, "") else None
        fb = dnet_of(base)
        fq = dnet_of(quote) if quote else 0.0
        flow = (fb - fq) if (fb is not None and fq is not None) else None
        bb = bias_of(base)
        bq = bias_of(quote) if quote else None
        if quote:
            bias = (bb - bq) if (bb is not None and bq is not None) else None
        else:
            bias = bb
        cval = None
        ser = [(d_, p_) for d_, p_ in closes(base, quote) if d_ in anc_map]
        if len(ser) >= 30:
            asc = list(reversed(ser))
            cval = corr(wret([p_ for _, p_ in asc]), wret([anc_map[d_] for d_, _ in asc]))
        cc = abs(cval) if cval is not None else None
        rows.append(judge(pair, flow, bias, cc))

    for ex in extras or []:
        rows.append(judge(ex["pair"], ex.get("flow"), ex.get("bias"), ex.get("corr")))

    t2 = max((abs(x["flow"]) for x in rows if x["flow"] is not None), default=0) or 1.0
    t3 = max((abs(x["bias"]) for x in rows if x["bias"] is not None), default=0) or 1.0
    for i, x in enumerate(rows):
        if x["verdict"] == "ANCHOR":
            x["score"] = -1.0
            continue
        sc = (abs(x["flow"]) / t2 if x["flow"] is not None else 0.0)
        sc += (abs(x["bias"]) / t3 if x["bias"] is not None else 0.0)
        sc += (40 - i) / 100000
        if x["verdict"] in ("TRADE LONG", "TRADE SHORT"):
            sc += 1.0
        elif x["verdict"] in ("LONG (flow)", "SHORT (flow)"):
            sc += 0.3
        if x["verdict"] == "AVOID":
            sc *= 0.2
        x["score"] = sc
    rows.sort(key=lambda x: -x["score"])
    rank = 0
    for x in rows:
        if x["verdict"] == "ANCHOR":
            x["rank"] = "A"
        else:
            rank += 1
            x["rank"] = rank
    meta = dict(n_avoid=sum(1 for x in rows if x["verdict"] == "AVOID"),
                n_aligned=sum(1 for x in rows if x["verdict"] in ("TRADE LONG", "TRADE SHORT")),
                n_wait=sum(1 for x in rows if x["verdict"] == "WAIT"),
                universe=len(rows))
    return rows, meta


def load():
    w = openpyxl.load_workbook(WB, data_only=True)

    qa = w["QA_Validation"]
    d = {}
    d["qa"] = (qa["B3"].value or "").strip()
    d["qa_ts"] = qa["B4"].value

    rows = load_csv()
    latest = datetime.date.fromisoformat(rows[-1]["date"])
    d["daily_latest"] = th_date(latest)
    d["prices"] = {}
    for sym, (label, col) in PRICE_MAP.items():
        p2, p3 = rows[-1][col], rows[-2][col]
        chg = (p2 / p3 - 1) * 100 if p2 and p3 else None
        d["prices"][sym] = dict(code=label, price=p2, chg=chg)

    xau_d = w["XAU"]["B2"].value
    d["cot_week"] = th_date(xau_d.date()) if isinstance(xau_d, datetime.datetime) else ""

    # weekly NC-net history per asset sheet (newest first)
    hist = {}
    for s in ASSET_SHEETS:
        ws = w[s]
        h = []
        r = 2
        while len(h) < 60:
            dc, oi = ws.cell(r, 2).value, ws.cell(r, 3).value
            nl, ns = ws.cell(r, 4).value, ws.cell(r, 5).value
            if dc is None or oi is None or nl is None or ns is None:
                break
            try:
                h.append(dict(oi=float(oi), net=float(nl) - float(ns)))
            except (TypeError, ValueError):
                break
            r += 1
        hist[s] = h
    d["dnet"] = {s: (h[0]["net"] - h[1]["net"]) if len(h) >= 2 else None for s, h in hist.items()}

    dash = w["Dashboard"]
    d["anchor"] = str(dash["B3"].value or "USDCAD").upper()
    try:
        d["cutoff"] = float(dash["D3"].value)
    except (TypeError, ValueError):
        d["cutoff"] = 0.7

    wc = w["COT_Weekly_Close"]
    hdr = {}
    for c in range(1, wc.max_column + 1):
        v = wc.cell(1, c).value
        if v:
            hdr[str(v)] = c
    weeks = []
    r = 2
    while wc.cell(r, 1).value is not None and len(weeks) < 60:
        weeks.append({k: wc.cell(r, c).value for k, c in hdr.items()})
        r += 1

    # SP500 (E-mini S&P 500): not in the workbook -> CFTC legacy COT + Yahoo ES=F
    extras, d["sp500"] = [], None
    try:
        cot = fetch_cftc_sp500()
        if len(cot) >= 2:
            pxmap = fetch_yahoo_daily("ES=F", "2y")
            cc = sp500_corr(d["anchor"], weeks, pxmap) if pxmap else None
            extras.append(dict(pair="SP500", flow=cot[0]["net"] - cot[1]["net"],
                               bias=(cot[0]["net"] / cot[0]["oi"]) if cot[0].get("oi") else None,
                               corr=(abs(cc) if cc is not None else None)))
            ds = sorted(pxmap)
            if len(ds) >= 2:
                d["sp500"] = dict(report=cot[0]["date"], px=pxmap[ds[-1]], prev=pxmap[ds[-2]])
    except Exception as e:
        print("sp500 skip:", e)

    all_rows, meta = compute_board(w, hist, weeks, d["anchor"], d["cutoff"], extras)
    d["all_pairs"] = all_rows
    d["board"] = all_rows[:10]
    d["board_meta"] = meta
    for b in all_rows:
        p2 = pair_quote(b["pair"], rows[-1])
        p1 = pair_quote(b["pair"], rows[-2]) if len(rows) >= 2 else None
        b["px"] = p2
        b["px_chg"] = ((p2 / p1 - 1) * 100) if (p2 and p1) else None
        if b["pair"] == "SP500" and d.get("sp500"):
            sp = d["sp500"]
            b["px"] = sp["px"]
            b["px_chg"] = ((sp["px"] / sp["prev"] - 1) * 100) if sp.get("prev") else None

    ia = w["Institutional_Analytics"]
    d["cards"] = []
    for r in range(5, 16):
        row = [ia.cell(r, c).value for c in range(1, 13)]
        if not row[0]:
            continue
        d["cards"].append(dict(sym=row[0], net=row[2], index=row[3], z=row[4], pctl=row[5],
                               commz=row[6], d4w=row[7], d13w=row[8], mom=row[9],
                               status=row[10], meaning=row[11]))

    th = (0.6, 0.4, 0.4)

    def verdict(v):
        if v is None:
            return "—"
        if abs(v) >= th[0]:
            return "ตามกันชัด" if v > 0 else "สวนทางชัด"
        return "ปานกลาง" if abs(v) >= th[1] else "แยกทาง"

    xs = [r["XAU"] for r in rows]
    ns = [r["NQ100"] for r in rows]
    d["corr"] = []
    for label, nd in (("Price 46W (230 วัน)", 230), ("Price 12W (60 วัน)", 60),
                      ("Price 20D (daily)", 20), ("Price 120D (daily)", 120),
                      ("Price 250D (daily)", 250)):
        v = corr(rets(xs, nd), rets(ns, nd))
        start = rows[max(0, len(rows) - 1 - nd)]["date"]
        src = f"daily_close.csv · {th_date(datetime.date.fromisoformat(start))} – {d['daily_latest']}"
        d["corr"].append(dict(label=label, value=v, src=src, verdict=verdict(v)))
    v20 = d["corr"][2]["value"]
    v46 = d["corr"][0]["value"]
    if v20 is None or v46 is None:
        d["corr_summary"] = "สรุป: รอข้อมูล"
    else:
        head = ("ไปด้วยกัน — ใช้ NQ ยืนยันจังหวะทองได้" if abs(v20) >= th[0] and v20 > 0
                else "สวนทางชัด — ใช้เป็นตัวกรองกลับทาง" if abs(v20) >= th[0]
                else "แยกทาง/อ่อน — อย่าใช้ NQ เป็นตัวยืนยัน เทรดตาม COT")
        d["corr_summary"] = f"สรุป: {head} · เส้นฐาน 46W = {v46:.2f} · Δ20D–46W = {v20 - v46:+.2f}"
    d["corr_th"] = th
    d["flow"] = flow_stats(w, rows)
    d["flow_pairs"] = flow_pairs_stats(d["dnet"], hist, rows)
    d["paxg_rows"] = load_cvd(PAXG_CSV)
    d["paxg"] = cvd_summary(d["paxg_rows"])
    d["eur_rows"] = load_cvd(EUR_CSV)
    d["eur"] = cvd_summary(d["eur_rows"])
    w.close()
    return d


def load_cvd(path):
    if not path.exists():
        return []
    out = []
    with open(path, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            try:
                out.append(dict(date=str(r["date"])[:10], buy=float(r["buy_quote"]),
                                sell=float(r["sell_quote"]), delta=float(r["delta"])))
            except (KeyError, ValueError, TypeError):
                continue
    out.sort(key=lambda x: x["date"])
    return out


def cvd_summary(rows):
    if not rows:
        return None
    last = rows[-1]
    vol = last["buy"] + last["sell"]
    return dict(date=last["date"], buy=last["buy"], sell=last["sell"], delta=last["delta"],
                vol=vol, delta_pct=(last["delta"] / vol * 100 if vol else None),
                cvd7=sum(r["delta"] for r in rows[-7:]),
                cvd30=sum(r["delta"] for r in rows[-30:]),
                n=len(rows), days7=min(7, len(rows)), days30=min(30, len(rows)))


def render_cvd_chart(rows, out_path, n=30, title="True CVD — ทองคำ (PAXGUSDT · Binance spot)",
                     foot="ที่มา: Binance data.binance.vision klines 1d (taker_buy_quote_volume) · PAXG = ทองคำ tokenized บน Binance spot (proxy) ไม่ใช่ COMEX GC futures · ไม่ใช่คำแนะนำการลงทุน"):
    if not rows:
        return False
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    from matplotlib.patches import Patch

    BG, PANEL, GRID = "#0b1016", "#0e141c", "#1d2836"
    TEXT, MUT, DIM = "#d7e1ef", "#8fa3bb", "#5d6f84"
    GREEN, RED, GOLD = "#2ea36b", "#e5534b", "#d4a94e"
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = ["Leelawadee UI", "Noto Sans Thai", "Loma",
                                       "Garuda", "Tahoma", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    win = rows[-n:]
    x = list(range(len(win)))
    dl = [r["delta"] / 1e6 for r in win]
    cvd, acc = [], 0.0
    for v in dl:
        acc += v
        cvd.append(acc)
    d0 = win[-1]["date"]
    y, m, dd = int(d0[:4]) + 543, int(d0[5:7]), int(d0[8:10])

    fig, ax = plt.subplots(figsize=(12.8, 5.2), dpi=150)
    fig.patch.set_facecolor(BG)
    fig.subplots_adjust(left=0.065, right=0.925, top=0.80, bottom=0.17)
    ax.set_facecolor(PANEL)
    ax.bar(x, dl, width=0.72, color=[GREEN if v >= 0 else RED for v in dl], zorder=2)
    ax.axhline(0, color=GRID, linewidth=1.0, zorder=3)
    ax.set_ylabel("Delta รายวัน ($M)", color=MUT, fontsize=8.5, labelpad=6)
    ax.grid(axis="y", color=GRID, linewidth=0.6, alpha=0.55)
    ax.set_axisbelow(True)
    ax2 = ax.twinx()
    ax2.plot(x, cvd, color=GOLD, linewidth=2.0, marker="o", markersize=3.2, zorder=5)
    ax2.set_ylabel("CVD สะสม ($M)", color=GOLD, fontsize=8.5, labelpad=6)
    step = max(1, len(x) // 10)
    ax.set_xticks(x[::step])
    ax.set_xticklabels([f"{int(r['date'][8:10])}/{int(r['date'][5:7])}" for r in win[::step]])
    ax.set_xlim(-0.8, len(x) - 0.2)
    for a in (ax, ax2):
        for sp in a.spines.values():
            sp.set_color(GRID)
        a.tick_params(colors=MUT, labelsize=8)
    ax2.tick_params(colors=GOLD, labelsize=8)
    ax.legend(handles=[Patch(color=GREEN, label="Delta บวก (ซื้อสุทธิ)"),
                       Patch(color=RED, label="Delta ลบ (ขายสุทธิ)"),
                       Line2D([0], [0], color=GOLD, lw=2, label="CVD สะสม")],
              loc="upper left", fontsize=8, frameon=False, labelcolor=TEXT)
    lo2, hi2 = min(cvd + [0.0]), max(cvd + [0.0])
    r2 = (hi2 - lo2) or 1.0
    ax2.set_ylim(lo2 - 0.10 * r2, hi2 + 0.24 * r2)
    ax2.text(0.988, 0.978, f"CVD {len(win)} วันล่าสุด {cvd[-1]:+,.1f}M", transform=ax2.transAxes,
             ha="right", va="top", fontsize=9, color=GOLD, weight="bold")
    fig.text(0.012, 0.968, title, fontsize=16, color=TEXT, weight="bold", va="top")
    fig.text(0.012, 0.915, f"แท่ง = Delta รายวัน (taker buy - taker sell, $M) · เส้น = CVD สะสม {len(win)} วัน · ปิด {dd}/{m}/{y} (เวลาไทย)",
             fontsize=9.2, color=MUT, va="top")
    fig.text(0.012, 0.022, foot, fontsize=8.2, color=DIM)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, facecolor=BG)
    plt.close(fig)
    return True


def render_charts():
    sys.path.insert(0, str(HERE))
    import ew_chart
    jobs = [("GC", "W1", "GC_W1.png", "ทองคำ GC (สปอต) — W1"),
            ("GC", "D1", "GC_D1.png", "ทองคำ GC (สปอต) — D1"),
            ("GC", "H1", "GC_H1.png", "ทองคำ GC (สปอต) — H1"),
            ("NQ", "D1", "NQ_D1.png", "Nasdaq NQ — D1")]
    out = []
    CHARTS.mkdir(parents=True, exist_ok=True)
    for sym, tf, fname, cap in jobs:
        try:
            res = ew_chart.render(sym, tf, CHARTS / fname)
            out.append(dict(file=f"charts/{fname}", cap=cap, meta=res))
            print("chart ok", fname, res["last"], res["last_date"])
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
    idx = c.get("index") or 0
    if str(c.get("status")) == "ปกติ":
        return "neutral"
    if idx >= 80:
        return "down"
    if idx <= 20:
        return "up"
    return "neutral"


def card_html(sym, price):
    p = price.get(sym) or {}
    chg = p.get("chg")
    ccls = "up" if (chg or 0) > 0 else ("down" if (chg or 0) < 0 else "neutral")
    dec = 2 if sym in ("USD", "XAU", "NQ100", "Oil", "JPY") else 4
    return f"""
    <article class="card pcard">
      <div class="sym">{esc(sym)} <span class="muted small">{esc(THAI.get(sym, sym))}</span></div>
      <div class="price">{num(p.get("price"), dec)} <span class="code">{esc(p.get("code", ""))}</span></div>
      <div class="chg {ccls}">{pct(chg, 2)} <span class="muted">vs ปิดก่อน</span></div>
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
    </article>"""


def build(d):
    aq = d.get("asset_q") or {}
    card_px = dict(d["prices"])
    for key in ("XAU", "NQ100"):
        a = aq.get(key) or {}
        if a.get("px"):
            card_px[key] = dict(price=a["px"], chg=a.get("chg"), code=a.get("code", ""))
    cards = "".join(card_html(c["sym"], card_px) for c in d["cards"])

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

    # ---- focus: gold + NQ (auto) ----
    by_sym = {c["sym"]: c for c in d["cards"]}
    flow_by = {f["sym"]: f for f in d["flow"]}
    c0, c2 = d["corr"][0], d["corr"][2]

    def focus_card(sym, title, sub):
        c = by_sym.get(sym) or {}
        p = card_px.get(sym) or {}
        f = flow_by.get(sym) or {}
        cls = idx_state_cls(c) if c else "neutral"
        ch = p.get("chg")
        ccls = "up" if (ch or 0) > 0 else ("down" if (ch or 0) < 0 else "muted")
        dec = 2 if sym in ("XAU", "NQ100") else 4
        extra = ""
        if sym == "XAU":
            a = aq.get("XAU") or {}
            if a.get("basis"):
                ts = th_dt(a.get("ts"))
                extra = (f'<p class="focus-sub">GC=F {num(a.get("fut"), 2)} – basis {num(a.get("basis"), 2)} = สปอต'
                         + (f' · quote {esc(ts)}' if ts else "") + "</p>")
            else:
                extra = '<p class="focus-sub">gold-api ใช้ไม่ได้รอบนี้ — แสดง GC=F ฟิวเจอร์สแทน</p>'
        elif sym == "NQ100":
            extra = '<p class="focus-sub">NQ=F ฟิวเจอร์ส (Yahoo) · ใช้แทนดัชนี ^NDX ในตาราง IA</p>'
        items = [("COT Index 46W", f"{num(c.get('index'), 0)}/100"),
                 ("ΔNet 1W (flow)", num(d.get("dnet", {}).get(sym), 0, True)),
                 ("Δ4W", num(c.get("d4w"), 0, True)),
                 ("Δ13W", num(c.get("d13w"), 0, True)),
                 ("Z 46W", num(c.get("z"), 2, True)),
                 ("Comm Z", num(c.get("commz"), 2, True)),
                 ("Flow สัปดาห์", esc(f.get("flag", "—")))]
        if sym == "XAU":
            items.append(("Corr NQ 46W", f"{num(c0['value'], 2, True)} {esc(c0['verdict'])}"))
            items.append(("Corr NQ 20D", f"{num(c2['value'], 2, True)} {esc(c2['verdict'])}"))
        kv = "".join(f"<div><dt>{k}</dt><dd>{v}</dd></div>" for k, v in items)
        return f"""
    <article class="focus-card{' gold' if sym == 'XAU' else ''}">
      <div class="idx-head"><div><span class="idx-sym">{esc(title)}</span> <span class="muted small">{esc(sub)}</span></div>{chip(c.get('status', ''), cls)}</div>
      <div class="focus-px"><b>{num(p.get('price'), dec)}</b><span class="code">{esc(p.get('code', ''))}</span><span class="chg {ccls}">{pct(ch, 2)}</span></div>
      {extra}
      <dl class="kv">{kv}</dl>
    </article>"""

    focus = focus_card("XAU", "XAUUSD", "ทองคำ (สปอต)") + focus_card("NQ100", "NQ100", "แนสแดก 100")

    def board_row_html(b):
        pair = str(b["pair"]).upper()
        dec = 3 if pair.endswith("JPY") else (2 if pair in ("XAUUSD", "NQ100", "OIL", "SP500") else 5)
        px, ch = b.get("px"), b.get("px_chg")
        if px is not None:
            ccls = "up" if (ch or 0) > 0 else ("down" if (ch or 0) < 0 else "muted")
            carrow = "▲" if (ch or 0) > 0 else ("▼" if (ch or 0) < 0 else "=")
            px_html = (f'<span class="px mono">{num(px, dec)}</span>'
                       f'<div class="small {ccls}">{carrow} {pct(ch, 2)}</div>')
        else:
            px_html = '<span class="muted">—</span>'
        fl = b.get("flow")
        fcls = "pos" if (fl or 0) > 0 else ("neg" if (fl or 0) < 0 else "muted")
        cq = b.get("corr")
        bc = b.get("bias")
        return (
            f"""<tr class="{verdict_cls(b['verdict'])}-row">
        <td class="mono">{esc(b['rank'])}</td><td><b>{esc(b['pair'])}</b></td>
        <td>{px_html}</td>
        <td class="mono {fcls}">{num(fl, 0, True) if fl is not None else '—'}</td>
        <td class="mono">{num(bc, 3, True) if bc is not None else '—'}</td>
        <td class="mono">{num(cq, 2) if cq is not None else '—'}</td>
        <td>{chip(b['verdict'], verdict_cls(b['verdict']))}</td><td>{esc(b['side'])}</td>
        <td class="muted">{esc(b['reason'])}</td></tr>""")

    board = "".join(board_row_html(b) for b in d["board"])
    usd_rows = [b for b in d["all_pairs"] if str(b["pair"]).upper() in MAJOR_TABLE]
    usd_rows.sort(key=lambda b: (1 if str(b["pair"]).upper() == d["anchor"] else 0, b["rank"] if isinstance(b["rank"], int) else 999))
    usd_table = "".join(board_row_html(b) for b in usd_rows)
    bm = d["board_meta"]
    guard = (f"anchor {d['anchor']} · corr cutoff {d['cutoff']:.2f} · คู่ทับ (AVOID) {bm['n_avoid']} คู่ · "
             f"flow+bias ทางเดียวกัน {bm['n_aligned']} คู่ · WAIT {bm['n_wait']} คู่ · จากทั้งหมด {bm['universe']} แถว")

    ia = "".join(
        f"""<tr><td><b>{esc(c['sym'])}</b></td><td class="mono">{num(c['net'], 0, True)}</td>
        <td class="mono">{num(c['index'], 0)}</td><td class="mono">{num(c['z'], 2, True)}</td>
        <td class="mono">{num(c['pctl'], 0)}</td><td class="mono">{num(c['commz'], 2, True)}</td>
        <td class="mono">{num(c['d4w'], 0, True)}</td><td class="mono">{num(c['d13w'], 0, True)}</td>
        <td class="mono">{pct(c['mom'], 1)}</td><td>{esc(c['status'])}</td><td class="muted small">{esc(c['meaning'])}</td></tr>"""
        for c in d["cards"])

    corr = "".join(
        f"""<div class="corr-row"><div class="corr-name">{esc(r['label'])}<div class="muted small">{esc(r['src'])}</div></div>
        <div class="corr-bar"><i class="{'up' if (r['value'] or 0) > 0 else 'down'}" style="width:{min(100, abs(float(r['value'] or 0)) * 100):.1f}%"></i></div>
        <div class="corr-val mono">{num(r['value'], 3, True)}</div>
        <div>{chip(r['verdict'], 'up' if r['verdict'] == 'ตามกันชัด' else ('warn' if r['verdict'] == 'ปานกลาง' else 'neutral'))}</div></div>"""
        for r in d["corr"])

    def th_iso(v):
        try:
            return th_date(datetime.date.fromisoformat(str(v)))
        except ValueError:
            return str(v or "—")

    charts = "".join(
        f"""<figure class="chart"><a href="{c['file']}" target="_blank" rel="noopener">
        <img src="{c['file']}" alt="{esc(c['cap'])}" loading="lazy"></a>
        <figcaption>{esc(c['cap'])} · ปิด {esc(th_iso(c['meta']['last_date']))} (เวลาไทย)</figcaption></figure>"""
        for c in d["charts"])

    def flow_px_cell(f):
        if f["sym"] == "XAU" and f.get("px_spot") is not None and d.get("xau_basis"):
            return (f'<span class="mono">{num(f["px_spot"], 2)} <span class="muted small">สปอต</span></span>'
                    f'<div class="small muted">GC=F {num(f.get("p2"), 2)} – basis {num(d["xau_basis"], 2)}</div>')
        dec2 = 4 if f["sym"] == "EUR" else 2
        return f'<span class="mono">{num(f.get("p2"), dec2)}</span>'

    flow = "".join(
        f"""<tr><td><b>{esc(f['sym'])}</b></td><td>{chip(f['flag'], f['cls'])}</td>
        <td class="mono">{num(f['d_oi'], 0, True)} <span class="muted small">({pct(f['d_oi_pct'], 2)})</span></td>
        <td>{flow_px_cell(f)}</td>
        <td class="mono">{f"{f['ratio']:.2f}x" if f['ratio'] is not None else "—"} {chip(f['vlbl'], f['vcls'])}
        <div class="small muted">{vol_prev_html(f)}</div></td>
        <td class="muted">{esc(f['why'])}</td></tr>"""
        for f in d["flow"])

    def flow_pair_row(f):
        dec = 3 if f["pair"].endswith("JPY") else 5
        p2, ch = f.get("px"), f.get("chg")
        if p2 is not None:
            ccls = "up" if (ch or 0) > 0 else ("down" if (ch or 0) < 0 else "muted")
            pxh = (f'<span class="mono">{num(p2, dec)}</span>'
                   f'<div class="small {ccls}">{pct(ch, 2)} <span class="muted">1W</span></div>')
        else:
            pxh = '<span class="muted">—</span>'
        legs = ""
        if f.get("fb") is not None and f.get("fq") is not None:
            legs = (f'<div class="small muted">{esc(f["base"])} {num(f["fb"], 0, True)} · '
                    f'{esc(f["quote"])} {num(f["fq"], 0, True)}</div>')
        fcls = "pos" if (f.get("flow") or 0) > 0 else ("neg" if (f.get("flow") or 0) < 0 else "muted")
        vh = '<span class="muted">—</span>'
        if f.get("ratio") is not None:
            vh = (f'<span class="mono">{f["ratio"]:.2f}x</span> {chip(f["vlbl"], f["vcls"])}'
                  f'<div class="small muted">{vol_prev_html(f)}</div>')
        elif not f.get("has_vol"):
            vh = '<span class="muted">—</span><div class="small muted">ไม่มี ETF proxy</div>'
        return f"""<tr><td><b>{esc(f['pair'])}</b></td><td>{chip(f['flag'], f['cls'])}</td>
        <td class="mono {fcls}">{num(f['flow'], 0, True)} <span class="muted small">({pct(f['flow_pct'], 2)} OI 2 ขา)</span>{legs}</td>
        <td>{pxh}</td>
        <td class="mono">{vh}</td>
        <td class="muted">{esc(f['why'])}</td></tr>"""

    flow_pairs = "".join(flow_pair_row(f) for f in d.get("flow_pairs") or [])
    sgn_cls = lambda v: "up" if v > 0 else ("down" if v < 0 else "muted")
    usd_s = lambda v: f"{'+' if v > 0 else ('-' if v < 0 else '')}${abs(v):,.0f}"

    def cvd_block(sm, heading, img, cap, alt):
        if not sm:
            return ""
        dv = sm["delta"]
        d_chip = chip("ซื้อสุทธิ" if dv > 0 else ("ขายสุทธิ" if dv < 0 else "สมดุล"),
                      "up" if dv > 0 else ("down" if dv < 0 else "neutral"))
        d_iso = th_iso(sm["date"])
        fig_h = ""
        if (CHARTS / img).exists():
            fig_h = (
                f'<figure class="chart cvdchart"><a href="charts/{img}" target="_blank" rel="noopener">'
                f'<img src="charts/{img}" alt="{esc(alt)}" loading="lazy"></a>'
                f'<figcaption>{esc(cap)} · แท่ง Delta รายวัน + เส้น CVD สะสม {sm["days30"]} วัน '
                f'· ปิด {esc(d_iso)} (เวลาไทย)</figcaption></figure>')
        return f"""<h3>{esc(heading)}</h3>
  <div class="cvdgrid">
    <div class="cvdbox"><div class="k">Delta ปิด {esc(d_iso)}</div><div class="v {sgn_cls(dv)}">{usd_s(dv)} <span class="small">({pct(sm["delta_pct"], 2)})</span></div><div class="small">{d_chip}</div></div>
    <div class="cvdbox"><div class="k">Buy / Sell วันนั้น</div><div class="v small mono">Buy ${sm["buy"]/1e6:,.2f}M · Sell ${sm["sell"]/1e6:,.2f}M</div><div class="small muted">Volume ${sm["vol"]/1e6:,.2f}M · ซีรีส์ {sm["n"]} วัน</div></div>
    <div class="cvdbox"><div class="k">CVD สะสม {sm["days7"]} วัน</div><div class="v {sgn_cls(sm["cvd7"])}">{usd_s(sm["cvd7"])}</div><div class="small muted">ผลรวม Delta {sm["days7"]} วันล่าสุด</div></div>
    <div class="cvdbox"><div class="k">CVD สะสม {sm["days30"]} วัน</div><div class="v {sgn_cls(sm["cvd30"])}">{usd_s(sm["cvd30"])}</div><div class="small muted">ผลรวม Delta {sm["days30"]} วันล่าสุด</div></div>
  </div>
  {fig_h}"""

    paxg_html = (
        cvd_block(d.get("paxg"), "True CVD — ทองคำ (PAXGUSDT · Binance spot · proxy)",
                  "PAXG_CVD.png", "True CVD ทองคำ — PAXGUSDT (Binance spot)",
                  "True CVD ทองคำ PAXGUSDT 30 วัน")
        + "\n  " + cvd_block(d.get("eur"), "True CVD — EUR (EURUSDT + EURUSDC · Binance spot · proxy)",
                            "EUR_CVD.png", "True CVD EUR — EURUSDT + EURUSDC (Binance spot)",
                            "True CVD EUR EURUSDT EURUSDC 30 วัน"))

    qa_ok = "PASS" in str(d["qa"])
    qa_chip = chip(d["qa"], "up" if qa_ok else "warn")
    ts = d["qa_ts"]
    if isinstance(ts, datetime.datetime):
        ts_txt = f"{ts.day}/{ts.month}/{ts.year + 543} {ts.strftime('%H:%M')} น."
    else:
        ts_txt = esc(str(ts or "—"))
    th_now = datetime.datetime.now(datetime.timezone.utc).astimezone(TH_TZ)
    b_th = d["corr_th"]
    xau_b = d.get("xau_basis")
    basis_txt = f"{num(xau_b, 2)}" if xau_b else "—"
    bmark = f"{th_now.day}/{th_now.month}/{th_now.year + 543} {th_now.strftime('%H:%M')}"
    upd_js = UPDATE_JS.replace("__TRIGGER_URL__", TRIGGER_URL)

    page = f"""<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#0b1016">
<meta name="build" content="{bmark}">
<title>COT AI Board — กระดานเทรด</title>
<link rel="stylesheet" href="styles.css">
</head>
<body>
<div class="wrap">
<header class="top">
  <div>
    <h1>COT AI <span class="dot">·</span> BOARD</h1>
    <p class="sub">COT งวด {esc(d['cot_week'] or '—')} · ราคาถึง {esc(d['daily_latest'])} · ตรวจสูตร workbook {ts_txt}</p>
  </div>
  <div class="qa">{qa_chip}<span class="muted small">ตรวจล่าสุด</span>
    <div class="upd"><button id="updBtn" type="button" aria-label="สั่งอัปเดตบอร์ดเดี๋ยวนี้">อัปเดตเลย</button><span id="updMsg" class="upd-msg"></span></div>
  </div>
</header>

<nav class="nav">
  <a href="#focus">ทองคำ &amp; NQ</a><a href="#cotidx">COT Index &amp; Z</a><a href="#assets">ราคา 11 ทรัพย์สิน</a>
  <a href="#board">กระดานคู่</a><a href="#usdmajors">คู่หลัก USD + XAU/NQ/OIL/SP500</a><a href="#ia">IA เต็มตาราง</a><a href="#corr">Corr</a><a href="#charts">กราฟราคา</a><a href="#flow">Flow proxy</a>
</nav>

<p class="note">อัปเดตอัตโนมัติบน GitHub Actions ทั้งหน้า (ไม่มีส่วนที่ต้องแก้มือ) · เวลาไทย: ราคา/กราฟ ทุกวัน ~12:45 น. และ ~05:30 น. จ.–ส. (หลังตลาดสหรัฐปิด) · COT งวดใหม่ เสาร์ ~08:00 น. · หน้าคือภาพนิ่ง ณ รอบ build ล่าสุด ไม่ใช่ราคาสด · anchor กระดาน: <b>{esc(d['anchor'])}</b> · cutoff |corr| {d['cutoff']:.2f}</p>

<section id="focus">
  <h2 class="sec">โฟกัสวันนี้ — ทองคำ &amp; NQ (อัตโนมัติ)</h2>
  <div class="focus-grid">{focus}</div>
</section>

<section id="cotidx">
  <h2 class="sec">COT Index &amp; Z — มาตรวัดกองทุน (V1700 · Institutional_Analytics)</h2>
  <p class="idx-sum">{idx_sum}</p>
  <div class="idx-grid">{idx_cards}</div>
  <div class="panel" style="margin-top:10px">
    <p class="small muted" style="margin:0"><b>COT Index 46W</b> = Net ของกองทุนอยู่ตรงไหนของช่วงต่ำสุด–สูงสุด 46 สัปดาห์ (0–100): <b>≥80 = ซื้อตึงมาก</b> (เสี่ยงกลับตัวลง) · <b>≤20 = ขายตึงมาก</b> (เอนเอียงเด้งขึ้น) · 40–60 = กลาง ·
    <b>Z 46W</b> = Net ห่างค่าเฉลี่ยกี่เท่าของ SD (|Z| ≥ 1.5 = ผิดปกติเชิงสถิติ มักเห็นก่อนจุดกลับตัว) · <b>Comm Z</b> = ผู้ค้าจริง/เฮดจ์เจอร์: ถ้าอยู่คนละทางกับสเปกที่ตึงสุดขั้ว = เงินฉลาดสวน (สัญญาณกลับตัว) ·
    ที่มา: ชีต Institutional_Analytics ใน COT_DATA.xlsx (V1700) · ตัวเลขเต็ม (Net, Pctl 48W, Comm Z, ΔNet 4W/13W, Δ3W) ดูที่ตาราง IA ด้านล่าง · ธง heuristic รายสัปดาห์แบบง่ายดูที่ส่วน Flow proxy ท้ายหน้า</p>
  </div>
</section>

<section id="assets">
  <h2 class="sec">ราคา 11 ทรัพย์สิน</h2>
  <div class="cards">{cards}</div>
  <p class="muted small">ราคาปิดล่าสุด (ไม่ใช่ราคาสด) — ฟิวเจอร์ส/ดัชนี/สกุลเงินจาก Yahoo (ปิดวันก่อน) · ทองคำ = สปอตจาก gold-api ณ เวลา build · DXY = DX-Y.NYB · NQ100 = NQ=F (ถ้าดึงไม่ได้ใช้ ^NDX จาก daily_close.csv) · ทองในตารางนี้ใช้สปอต ไม่ใช่ GC=F</p>
</section>

<section id="board">
  <h2 class="sec">กระดานเลือกคู่เทรด TOP 10</h2>
  <div class="scroll"><table class="tbl board">
    <thead><tr><th>#</th><th>Pair</th><th>ราคาติ๊กเกอร์</th><th>Flow 1W</th><th>%Bias</th><th>|Corr| vs anchor</th><th>Verdict</th><th>ทิศ</th><th>เหตุผล</th></tr></thead>
    <tbody>{board}</tbody></table></div>
  <p class="muted small">{esc(guard)}</p>
  <p class="muted small">คำนวณใหม่ทุก build ใน Python จากข้อมูล CFTC ใน workbook (ไม่พึ่งคอลัมน์สูตรที่พังใน Excel): <b>Flow 1W</b> = ΔNet NC ของสกุลเงิน base – quote (งวดล่าสุดเทียบงวดก่อน จากชีตสินทรัพย์) · <b>%Bias</b> = (Net/OI) ของ base – quote · <b>|Corr|</b> = |corr| ผลตอบแทนรายสัปดาห์ 46 สัปดาห์ของคู่เทียบ anchor ({esc(d['anchor'])}) จากราคาปิดใน COT_Weekly_Close · Verdict: AVOID เมื่อ |corr| ≥ {d['cutoff']:.2f} · TRADE LONG/SHORT เมื่อ flow กับ bias ทางเดียวกัน · WAIT เมื่อขัดกัน · XAUUSD ใช้ ΔNet(XAU) – ΔNet(USD), NQ100/OIL ใช้ ΔNet ของตัวเอง (ไม่มี bias)</p>
  <p class="muted small">ราคาติ๊กเกอร์ = ปิดล่าสุดจาก Yahoo (คู่ <span class="mono">=X</span> · ถ้าดึงไม่ได้ใช้ cross จาก <span class="mono">daily_close.csv</span> · XAUUSD ใช้สปอต, NQ100/OIL ใช้ราคาฟิวเจอร์ส)</p>
</section>

<section id="usdmajors">
  <h2 class="sec">คู่เงินหลัก USD 7 คู่ + XAU · NQ · OIL · SP500 (อัตโนมัติ)</h2>
  <div class="scroll"><table class="tbl board">
    <thead><tr><th>#</th><th>Pair</th><th>ราคาติ๊กเกอร์</th><th>Flow 1W</th><th>%Bias</th><th>|Corr| vs anchor</th><th>Verdict</th><th>ทิศ</th><th>เหตุผล</th></tr></thead>
    <tbody>{usd_table}</tbody></table></div>
  <p class="muted small">คู่เงินหลักที่มี USD: EURUSD · GBPUSD · AUDUSD · NZDUSD · USDJPY · USDCHF · USDCAD (anchor) + สินทรัพย์: XAUUSD (ทองคำ สปอต) · NQ100 · OIL · SP500 (E-mini S&P 500 — CFTC COT + ES=F จาก Yahoo; ไม่อยู่ในเวิร์กบุ๊ก ดึงอัตโนมัติทุก build) · %Bias ของ NQ100/OIL/SP500 = Net/OI ของตัวเอง (ไม่มีขา quote) · เรียงตามคะแนนความพร้อม (เลข # = อันดับจากทั้งหมด {bm['universe']} แถว) · ค่า Flow/Bias/Corr/Verdict ชุดเดียวกับกระดาน TOP 10 ด้านบน</p>
</section>

<section id="ia">
  <h2 class="sec">Institutional Analytics — เต็มตาราง</h2>
  <div class="scroll"><table class="tbl ia">
    <thead><tr><th>สินทรัพย์</th><th>Net NC</th><th>Index</th><th>Z</th><th>Pctl</th><th>Comm Z</th><th>Δ4W</th><th>Δ13W</th><th>Δ3W / ช่วง 46W</th><th>สถานะ</th><th>อ่านความหมาย</th></tr></thead>
    <tbody>{ia}</tbody></table></div>
  <p class="muted small"><b>Δ3W / ช่วง 46W (%)</b> = Net ขยับกี่ % ของช่วง 46 สัปดาห์ใน 3 สัปดาห์ (±20% ขึ้นไป = ไหลแรงผิดปกติ · ค่าเกิน 100% = ขยับ 3 สัปดาห์แรงกว่าทั้งช่วง 46 สัปดาห์) · ΔNet 4W/13W = เงิน Non-Commercial ไหลเข้า (+) / ออก (-) เทียบช่วง 28/91 วันก่อนหน้า (±7 วัน)</p>
</section>

<section id="corr">
  <h2 class="sec">XAU × NQ100 — ไปด้วยกันไหม</h2>
  <div class="panel">
    <div class="corr-list">{corr}</div>
    <p class="verdict-box">{esc(d['corr_summary'])}</p>
    <p class="muted small">คำนวณใหม่ทุกครั้งที่ build จาก <span class="mono">data/daily_close.csv</span> (ผลตอบแทนรายวัน ย้อนหลัง N วัน · ช่วงวันที่แสดงใต้ชื่อแถว) · เกณฑ์: |r| ≥ {esc(b_th[0])} ใช้ยืนยัน · &lt; {esc(b_th[1])} แยกทาง · Δ20D–46W ≥ {esc(b_th[2])} = regime ชั่วคราว · Correlation ไม่บอก lead-lag</p>
  </div>
</section>

<section id="charts">
  <h2 class="sec">กราฟราคา + ZigZag/Fib อัตโนมัติ</h2>
  <div class="charts">{charts}</div>
  <p class="muted small">อัปเดตอัตโนมัติจาก Yahoo ทุกวัน (แท่งเทียน + ZigZag + ไฟโบย้อนหลัง) · ไม่มีการนับเวฟด้วยมือบนบอร์ด · ทองคำแสดงเป็นสปอต: GC=F – basis {basis_txt} (gold-api) · W1/H1 แท่งล่าสุดเป็นเช้าวันเสาร์เวลาไทย (ปิดตลาดศุกร์ฝั่งสหรัฐ) จึงลงวันถัดจากกราฟ D1</p>
</section>

<section id="flow">
  <h2 class="sec">Flow proxy — เงินเข้า/ออก 4 สินทรัพย์ + คู่หลัก USD (ตัวเสริม · heuristic สั้น ๆ)</h2>
  <p class="muted small" style="margin:0 0 8px">ธงด้านล่างเป็นกฎเร็ว ๆ จาก OI + ราคารายสัปดาห์ (ไม่ใช่ตัวชี้วัดหลัก) — ตัววัดกองทุนจริงดูที่ <a href="#cotidx">COT Index &amp; Z</a> ด้านบน</p>
  <div class="scroll"><table class="tbl flow">
    <thead><tr><th>สินทรัพย์</th><th>Flow สัปดาห์</th><th>ΔOI (สัปดาห์)</th><th>ราคา 1W</th><th>Volume / เฉลี่ย 20D</th><th>อ่านว่า</th></tr></thead>
    <tbody>{flow}</tbody></table></div>
  <h3>คู่เงินหลัก USD — เงินเข้า/ออก 7 คู่</h3>
  <div class="scroll"><table class="tbl flow">
    <thead><tr><th>คู่</th><th>Flow สัปดาห์</th><th>ΔFlow 1W (สัญญา)</th><th>ราคา 1W</th><th>Volume / เฉลี่ย 20D</th><th>อ่านว่า</th></tr></thead>
    <tbody>{flow_pairs}</tbody></table></div>
  {paxg_html}
  <div class="panel" style="margin-top:10px">
    <p class="small" style="margin:0 0 6px"><b>วิธีอ่าน Volume</b> — ratio = volume วันล่าสุด ÷ เฉลี่ย 20 วัน:
    <b>≥ 1.2x = หนุน</b> (นับว่ายืนยันแรง) · 0.8–1.2x = ปกติ · <b>&lt; 0.8x = เบา</b> (การขึ้น/ลงยังไม่น่าเชื่อถือ)<br>
    บรรทัดล่าง = volume ล่าสุดเทียบวันก่อนหน้า (<span class="up">▲ เพิ่ม</span> / <span class="down">▼ ลด</span>) — ดูว่า volume กำลังโตขึ้นหรือหดลง</p>
    <p class="small muted" style="margin:0 0 6px"><b>ธงเงินflow</b> — ราคา↑+OI↑ = เงินใหม่เข้า · ราคา↑+OI↓ = short covering · ราคา↓+OI↑ = เงินใหม่ short · ราคา↓+OI↓ = long liquidation · ถ้า |ΔOI| &lt; 0.5% หรือ |ราคา 1W| &lt; 0.4% = <b>ไม่ชัด/ทรงตัว</b> (ถือเป็น noise ไม่ตีความ)</p>
    <p class="small muted" style="margin:0 0 6px"><b>คู่เงินหลัก USD</b> — Flow 1W = ΔNet long กองทุนของ base ลบ quote (CFTC รายสัปดาห์ เช่น EURUSD = ΔNet EUR – ΔNet USD) · flow บวก = กองทุนเพิ่ม long base (หนุนคู่ขึ้น) · ลบ = ลด long base/หนุน quote (กดคู่ลง) · บรรทัดล่างโชว์ ΔNet แต่ละขา · "(..% OI 2 ขา)" = flow คิดเป็น % ของ OI สองสกุลรวม · เกณฑ์ไม่ชัด: |Flow| &lt; 0.5% ของ OI สองขารวม (ไม่ใช้เกณฑ์ราคา) · ราคา 1W = ปิดล่าสุดเทียบ 5 วันทำการก่อน (daily_close.csv) · Volume ของคู่ = ETF proxy รายสกุล (CurrencyShares, Yahoo): FXE EUR · FXB GBP · FXA AUD · FXY JPY · FXF CHF · FXC CAD · คู่ USDxxx ใช้ ETF ของสกุล quote (กิจกรรมของสกุลนั้น) · NZDUSD ไม่มี ETF สกุล NZD จึงโชว์ — · ratio และเกณฑ์ หนุน/ปกติ/เบา คิดแบบเดียวกับตารางบน · ETF สกุลเงินมีสภาพคล่องต่ำ (โดยเฉพาะ FXB/FXC/FXY) ratio จึงแกว่งแรงกว่า ETF ดัชนี — ใช้เป็นข้อมูลเสริม ไม่ใช่ volume จริงของฟิวเจอร์ส</p>
    <p class="small muted" style="margin:0 0 6px"><b>True CVD ทองคำ (PAXGUSDT · Binance spot)</b> — Delta = taker buy – taker sell ต่อวัน (taker_buy_quote_volume จาก Binance kline 1d, archive data.binance.vision ฟรี ไม่ต้องใช้ API key) · CVD = ผลรวม Delta สะสม · PAXG คือทองคำ tokenized ที่ซื้อขายบน Binance spot คนละสนามกับ COMEX GC futures — ใช้เป็น proxy กระแสเงินทองคำรายวันเท่านั้น · อัปเดตอัตโนมัติทุก build ถึงเมื่อวาน (UTC)</p>
    <p class="small muted" style="margin:0 0 6px"><b>True CVD EUR (EURUSDT + EURUSDC)</b> — รวม 2 ตลาด EUR บน Binance spot เป็นขาเดียว (buy/sell quote รวมกัน, USDT/USDC ถือเป็น $1) · proxy กระแสเงิน EUR รายวัน ไม่ใช่ EURUSD interbank · คู่ GU · AU · NJ · UJ · UC · UF ไม่มีตลาดบน Binance จึงไม่มี True CVD — ใช้คอลัมน์ Volume ETF proxy ในตารางด้านบนแทน</p>
    <p class="small muted" style="margin:0">OI/Net NC = รายสัปดาห์ (CFTC วันอังคาร ออกศุกร์) · ราคา 1W ของทองคำแสดงเป็นสปอต = GC=F – basis {basis_txt} · Volume รายวัน = ETF proxy (Yahoo): GLD ทอง · QQQ NQ · USO น้ำมัน · FXE EUR · FXB GBP · FXA AUD · FXY JPY · FXF CHF · FXC CAD (volume ฟิวเจอร์บน Yahoo มาช้าและคัดลอกค่าเก่า) · ไม่ใช่ realtime — บอกสถานะ "หลังตลาดปิด" เท่านั้น</p>
  </div>
</section>

<footer>
  <p>ข้อมูล COT จาก CFTC · ราคา/กราฟจาก Yahoo · สร้างด้วย COT AI · build {th_now.day}/{th_now.month}/{th_now.year + 543} {th_now.strftime('%H:%M')} น. (เวลาไทย)</p>
  <p class="muted">เพื่อการศึกษา ไม่ใช่คำแนะนำการลงทุน · ตัวเลขเป็น snapshot ไม่ใช่ราคาสด</p>
</footer>
</div>
<script>{upd_js}</script>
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
.upd{margin-top:6px;display:flex;flex-direction:column;align-items:flex-end;gap:4px}
.upd button{font-family:inherit;font-size:calc(13px*var(--site-type,1));font-weight:700;color:var(--site-on-accent);background:var(--site-accent);border:0;border-radius:999px;padding:8px 18px;min-height:38px;cursor:pointer;display:inline-flex;align-items:center;gap:7px}
.upd button:disabled{opacity:.65;cursor:default}
.upd button.busy::before{content:"";width:12px;height:12px;border:2px solid rgba(11,16,22,.35);border-top-color:#0b1016;border-radius:50%;animation:spin .8s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.upd-msg{font-size:calc(11.5px*var(--site-type,1));color:var(--site-muted);text-align:right;max-width:230px}
.upd-msg.ok{color:var(--up)} .upd-msg.warn{color:#e08a3c}
.cvdgrid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:10px 0 12px}
@media(max-width:820px){.cvdgrid{grid-template-columns:repeat(2,1fr)}}
.cvdbox{background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);padding:10px 12px}
.cvdbox .k{font-size:11.5px;color:var(--site-muted);margin-bottom:4px}
.cvdbox .v{font-size:19px;font-weight:700;font-variant-numeric:tabular-nums;line-height:1.25}
.cvdbox .v.small{font-size:13.5px;font-weight:600}
.cvdchart{max-width:820px}
.nav{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 calc(12px*var(--site-space,1));font-size:calc(12.5px*var(--site-type,1))}
.nav a{background:var(--site-surface);border:1px solid var(--site-border);border-radius:999px;padding:4px 11px;color:var(--site-fg);transition:border-color calc(180ms*var(--site-motion,1))}
.nav a:hover{border-color:var(--site-accent)}
.note{background:var(--site-surface);border:1px solid var(--site-border);border-left:3px solid var(--site-accent);
  border-radius:var(--site-radius);padding:10px 12px;font-size:calc(12.5px*var(--site-type,1));color:var(--site-muted);margin:0 0 calc(18px*var(--site-space,1))}
section{margin:0 0 calc(26px*var(--site-space,1))}
.sec{margin-top:calc(26px*var(--site-space,1))}
.panel{background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);
  padding:calc(14px*var(--site-space,1))}
.focus-grid{display:grid;grid-template-columns:1.15fr 1fr;gap:12px}
.focus-grid>*{min-width:0}
@media(max-width:820px){.focus-grid{grid-template-columns:1fr}}
.focus-card{background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);padding:14px}
.focus-card.gold{border-top:3px solid var(--gold)}
.focus-px{display:flex;align-items:baseline;gap:8px;flex-wrap:wrap;margin:2px 0 2px;font-variant-numeric:tabular-nums}
.focus-px b{font-size:calc(28px*var(--site-type,1));line-height:1.15}
.focus-px .chg{margin:0;font-size:calc(14px*var(--site-type,1));font-weight:600}
.focus-sub{margin:0 0 8px;color:var(--site-muted);font-size:calc(11.5px*var(--site-type,1))}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:10px}
.card{background:var(--site-surface);border:1px solid var(--site-border);border-radius:var(--site-radius);padding:12px}
.card-top{display:flex;justify-content:space-between;align-items:flex-start;gap:6px}
.sym{font-weight:700;font-size:calc(15px*var(--site-type,1))}
.card .sub{font-size:calc(11.5px*var(--site-type,1));color:var(--site-muted)}
.price{font-size:calc(20px*var(--site-type,1));font-weight:700;margin-top:8px;font-variant-numeric:tabular-nums}
.pcard .price{font-size:calc(18px*var(--site-type,1));margin-top:6px}
.pcard .chg{margin-bottom:0}
.code{font-size:calc(11px*var(--site-type,1));color:var(--site-muted);font-weight:400}
.chg{font-size:calc(12px*var(--site-type,1));margin-bottom:10px;font-variant-numeric:tabular-nums}
.chg.up{color:var(--up)} .chg.down{color:var(--down)}
.muted{color:var(--site-muted)} .small{font-size:calc(11.5px*var(--site-type,1))}
.pos{color:var(--up)} .neg{color:var(--down)}
.kv{display:grid;grid-template-columns:1fr 1fr;gap:2px 10px;margin:0;font-size:calc(11.5px*var(--site-type,1))}
.kv div{display:flex;justify-content:space-between;gap:8px;border-bottom:1px dashed #16202c;padding:2px 0}
.kv dt{color:var(--site-muted);margin:0} .kv dd{margin:0;font-variant-numeric:tabular-nums;text-align:right}
.idx-sum{background:#101822;border:1px solid var(--site-border);border-left:3px solid var(--site-accent);border-radius:8px;padding:8px 10px;margin:0 0 10px;font-size:calc(12.5px*var(--site-type,1))}
.idx-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:10px}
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
.idx-flags{display:flex;gap:6px;flex-wrap:wrap;margin:0}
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
.tbl.board{min-width:1080px}
.tbl.board td:nth-child(8){white-space:nowrap}
.px{font-size:calc(13.5px*var(--site-type,1));font-weight:700}
.tbl.ia{min-width:1100px}
.tbl.flow{min-width:680px}
.tbl.flow td:last-child{min-width:210px}
.mono{font-family:ui-monospace,"Cascadia Mono",Consolas,monospace;font-variant-numeric:tabular-nums;white-space:nowrap}
.up-row td:first-child{box-shadow:inset 3px 0 0 var(--up)}
.down-row td:first-child{box-shadow:inset 3px 0 0 var(--down)}
.warn-row td:first-child{box-shadow:inset 3px 0 0 #c99a2e}
.corr-list{display:grid;gap:6px}
.corr-row{display:grid;grid-template-columns:230px 1fr 64px 96px;gap:8px;align-items:center;font-size:calc(12.5px*var(--site-type,1))}
@media(max-width:720px){.corr-row{grid-template-columns:150px 1fr 58px;grid-auto-rows:auto}.corr-row .chip{grid-column:3}}
.corr-bar{height:8px;background:#101a25;border:1px solid var(--site-border);border-radius:999px;overflow:hidden}
.corr-bar i{display:block;height:100%}
.corr-bar i.up{background:var(--up)} .corr-bar i.down{background:var(--down)}
.corr-val{text-align:right}
.verdict-box{background:#1a1710;border:1px solid #4d3f1d;border-radius:8px;padding:9px 11px;margin:12px 0 6px;font-weight:600;font-size:calc(13px*var(--site-type,1))}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:12px}
@media(max-width:900px){.charts{grid-template-columns:1fr}}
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
    apply_basis_to_flow(data)
    fill_board_prices(data)
    data["charts"] = render_charts()
    try:
        render_cvd_chart(data.get("paxg_rows") or [], CHARTS / "PAXG_CVD.png")
        render_cvd_chart(data.get("eur_rows") or [], CHARTS / "EUR_CVD.png",
                         title="True CVD — EUR (EURUSDT + EURUSDC · Binance spot)",
                         foot="ที่มา: Binance data.binance.vision klines 1d (taker_buy_quote_volume) · EURUSDT + EURUSDC รวมกัน = proxy กระแสเงิน EUR บน Binance spot ไม่ใช่ EURUSD interbank · ไม่ใช่คำแนะนำการลงทุน")
    except Exception as e:
        print("cvd chart fail", e)
    (DIST / "styles.css").write_text(CSS, encoding="utf-8")
    (DIST / "index.html").write_text(build(data), encoding="utf-8")
    print("built:", DIST / "index.html")
    print("board:", [(b["pair"], b["verdict"]) for b in data["board"]])
    print("flow:", [(f["sym"], f["flag"]) for f in data["flow"]])
