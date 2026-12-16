# -*- coding: utf-8 -*-
"""EW chart writer: Yahoo OHLC -> dark Thai chart PNG.

Two modes:
- default (no `ew`): ZigZag swings + fib retracement of the last leg (auto).
- `ew` overlay (data/ew_count.json): a hand-checked wave count (pivots,
  zones, trigger lines, projection) is drawn over the candles; the candles
  still refresh from Yahoo on every build. GC charts are shown in spot
  (futures - live basis from gold-api.com, fallback basis_default).
"""
import json
import re
import threading
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

EW_ROOT = Path(__file__).resolve().parent.parent / "public" / "charts"
TH = timezone(timedelta(hours=7))
TH_MON = ["", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]

INSTRUMENTS = {
    "GC":  dict(yahoo="GC=F",     label="ทองคำ GC",   spot=True, basis_default=20.0),
    "NQ":  dict(yahoo="NQ=F",     label="Nasdaq NQ"),
    "DX":  dict(yahoo="DX-Y.NYB", label="ดอลลาร์ DX"),
    "EUR": dict(yahoo="6E=F",     label="ยูโร 6E"),
    "GBP": dict(yahoo="6B=F",     label="ปอนด์ 6B"),
    "CAD": dict(yahoo="6C=F",     label="แคนาดา 6C"),
    "AUD": dict(yahoo="6A=F",     label="ออสซี่ 6A"),
    "NZD": dict(yahoo="6N=F",     label="นิวซีแลนด์ 6N"),
    "CHF": dict(yahoo="6S=F",     label="ฟรังค์ 6S"),
    "JPY": dict(yahoo="6J=F",     label="เยน 6J"),
    "WTI": dict(yahoo="CL=F",     label="WTI CL"),
}
TFS = {
    "W1":  dict(interval="1wk", range="6y",  maxbars=320, atr_mult=1.0),
    "D1":  dict(interval="1d",  range="2y",  maxbars=520, atr_mult=0.75),
    "H1":  dict(interval="1h",  range="3mo", maxbars=800, atr_mult=1.5),
    "M15": dict(interval="15m", range="60d", maxbars=800, atr_mult=2.5),
}
YAHOO = "https://query1.finance.yahoo.com/v8/finance/chart/{sym}?interval={iv}&range={rg}"
SPOT_URL = "https://api.gold-api.com/price/XAU"

BG, PANEL, GRID = "#0b1016", "#0e141c", "#1d2836"
TEXT, MUT, DIM = "#d7e1ef", "#8fa3bb", "#5d6f84"
RED, GREEN = "#e5534b", "#2ea36b"
UP, DN = GREEN, RED  # ขึ้นเขียว ลงแดง (มาตรฐานไทย)
GOLD, ORG, BLU = "#d4a94e", "#e08a3c", "#5aa7d8"

_RENDER_LOCK = threading.Lock()


def _get_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    return json.load(urllib.request.urlopen(req, timeout=40))


def fetch_ohlc(sym_key, tf):
    if sym_key not in INSTRUMENTS:
        raise ValueError(f"ไม่รู้จักสินค้า {sym_key}")
    if tf not in TFS:
        raise ValueError(f"ไม่รู้จัก timeframe {tf}")
    cfg = TFS[tf]
    url = YAHOO.format(sym=urllib.parse.quote(INSTRUMENTS[sym_key]["yahoo"]),
                       iv=cfg["interval"], rg=cfg["range"])
    res = _get_json(url)["chart"]["result"][0]
    ts = res["timestamp"]
    q = res["indicators"]["quote"][0]
    bars = []
    for i, t in enumerate(ts):
        o, h, l, c = q["open"][i], q["high"][i], q["low"][i], q["close"][i]
        if None in (o, h, l, c):
            continue
        bars.append(dict(t=datetime.fromtimestamp(t, TH), o=float(o), h=float(h),
                         l=float(l), c=float(c)))
    if not bars:
        raise RuntimeError("Yahoo ไม่คืนข้อมูล")
    return bars[-cfg["maxbars"]:]


def atr(bars, n=14):
    trs = []
    for i in range(1, len(bars)):
        b, pc = bars[i], bars[i - 1]["c"]
        trs.append(max(b["h"] - b["l"], abs(b["h"] - pc), abs(b["l"] - pc)))
    if not trs:
        return 0.0
    w = trs[-n:]
    return sum(w) / len(w)


def zigzag(bars, dev):
    piv, trend = [], 0
    hi = lo = bars[0]["c"]
    hi_i = lo_i = 0
    for i, b in enumerate(bars):
        c = b["c"]
        if c > hi:
            hi, hi_i = c, i
        if c < lo:
            lo, lo_i = c, i
        if trend >= 0 and hi - c >= dev and hi_i > (piv[-1][0] if piv else -1):
            piv.append((hi_i, hi, "H"))
            trend, lo, lo_i = -1, c, i
        elif trend <= 0 and c - lo >= dev and lo_i > (piv[-1][0] if piv else -1):
            piv.append((lo_i, lo, "L"))
            trend, hi, hi_i = 1, c, i
    tail = (hi_i, hi, "H") if trend >= 0 else (lo_i, lo, "L")
    if not piv or tail[0] != piv[-1][0]:
        piv.append(tail)
    return piv


def _axis_date(b):
    d = b["t"]
    return f"{d.day} {TH_MON[d.month]}"


def _axis_dt(b):
    d = b["t"]
    return f"{d.day} {TH_MON[d.month]} {d:%H:%M}"


_BASIS_CACHE = {}


def fetch_basis(last_fut, default):
    if "b" not in _BASIS_CACHE:
        b = None
        try:
            spot = float(_get_json(SPOT_URL)["price"])
            if spot > 0 and abs(last_fut - spot) < 0.05 * last_fut:
                b = round(last_fut - spot, 1)
        except Exception:
            pass
        _BASIS_CACHE["b"] = default if b is None else b
    return _BASIS_CACHE["b"]


def render(sym_key, tf, out_path=None, ew=None):
    import matplotlib
    matplotlib.use("Agg")
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.patches import Rectangle
    import matplotlib.dates  # noqa: F401  (ensures date locators load)

    matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["font.sans-serif"] = ["Leelawadee UI", "Noto Sans Thai", "Loma",
                                                  "Garuda", "Kinnari", "Tahoma", "DejaVu Sans"]
    matplotlib.rcParams["axes.unicode_minus"] = False

    inst = INSTRUMENTS[sym_key]
    bars = fetch_ohlc(sym_key, tf)
    has_time = tf in ("H1", "M15")
    if ew and (ew.get("crop") or {}).get("from"):
        cut = ew["crop"]["from"]
        bars = [b for b in bars
                if b["t"].strftime("%Y-%m-%d %H:%M" if has_time else "%Y-%m-%d") >= cut]
        if len(bars) < 10:
            raise RuntimeError(f"crop ไม่พอข้อมูล ({cut})")
    last_fut = bars[-1]["c"]
    basis = 0.0
    if inst.get("spot"):
        basis = fetch_basis(last_fut, float(inst.get("basis_default", 0.0)))
        bars = [dict(b, o=b["o"] - basis, h=b["h"] - basis, l=b["l"] - basis, c=b["c"] - basis)
                for b in bars]
    n = len(bars)
    last = bars[-1]
    last_d = last["t"]
    lo_p = min(b["l"] for b in bars)
    hi_p = max(b["h"] for b in bars)

    dec = 1 if ew else (5 if last["c"] < 0.05 else (4 if last["c"] < 10 else 2))
    fmt = lambda v: f"{v:,.{dec}f}"  # noqa: E731

    def fill(t):
        return re.sub(r"\{([0-9]+(?:\.[0-9]+)?)\}",
                      lambda m: fmt(float(m.group(1)) - basis), t or "")

    dev, piv = None, []
    if not ew:
        dev = max(TFS[tf]["atr_mult"] * atr(bars), 1e-9)
        piv = zigzag(bars, dev)
        for _ in range(5):
            if len(piv) <= 70:
                break
            dev *= 1.25
            piv = zigzag(bars, dev)

    with _RENDER_LOCK:
        fig = Figure(figsize=(12.8, 7.2), dpi=150, facecolor=BG)
        FigureCanvasAgg(fig)
        ax = fig.add_axes([0.055, 0.075, 0.845, 0.79])
        ax.set_facecolor(PANEL)
        for s in ax.spines.values():
            s.set_color(GRID)
        ax.tick_params(colors=MUT, labelsize=8)
        ax.grid(color=GRID, linewidth=0.6, alpha=0.55)
        ax.set_axisbelow(True)

        body_w = 0.62
        for i, b in enumerate(bars):
            col = UP if b["c"] >= b["o"] else DN
            ax.vlines(i, b["l"], b["h"], color=col, linewidth=0.8)
            o_y, c_y = sorted((b["o"], b["c"]))
            ax.add_patch(Rectangle((i - body_w / 2, o_y), body_w, max(c_y - o_y, 1e-9),
                                   facecolor=col, edgecolor=col, linewidth=0.4))

        ext = 30 if ew else 17
        ax.set_xlim(-2, n + ext)
        if ew:
            lv = [z[k] - basis for z in ew.get("zones", []) for k in ("lo", "hi")]
            lv += [ln["px"] - basis for ln in ew.get("lines", [])]
            lv += [p["px"] - basis for p in ew.get("pivots", [])]
            if ew.get("proj"):
                lv.append(ew["proj"]["to"] - basis)
            if lv:
                lo_p, hi_p = min([lo_p] + lv), max([hi_p] + lv)
        pad = (hi_p - lo_p) * 0.06 or hi_p * 0.01
        ax.set_ylim(lo_p - pad, hi_p + pad * 1.2)
        yr = (hi_p + pad * 1.2) - (lo_p - pad)
        margin = []  # (y, text, color) ; color None = last-price box

        def idx_of(dt):
            want_time = ":" in dt
            ref = datetime.strptime(dt, "%Y-%m-%d %H:%M" if want_time else "%Y-%m-%d").replace(tzinfo=TH)
            lim = 3 * 3600 if want_time else 8 * 86400
            best, bi = 1e18, None
            for i, b in enumerate(bars):
                tt = b["t"] if want_time else b["t"].replace(hour=0, minute=0, second=0)
                d = abs((tt - ref).total_seconds())
                if d < best:
                    best, bi = d, i
            return bi if bi is not None and best <= lim else None

        if ew:
            zcol = {"gold": GOLD, "blu": BLU, "cred": RED, "org": ORG}
            for z in ew.get("zones", []):
                zlo, zhi = z["lo"] - basis, z["hi"] - basis
                col = zcol.get(z.get("color", "gold"), GOLD)
                ax.axhspan(zlo, zhi, color=col, alpha=0.11, zorder=0)
                for yy in (zlo, zhi):
                    ax.plot([0, n + ext - 2], [yy, yy], color=col, lw=0.8,
                            ls=(0, (4, 3)), alpha=0.55, zorder=2)
                margin.append(((zlo + zhi) / 2, f"{z.get('tag', 'โซน')} {fmt(zlo)}–{fmt(zhi)}", col))
            for ln in ew.get("lines", []):
                yy = ln["px"] - basis
                col = zcol.get(ln.get("color", "cred"), RED)
                i0 = idx_of(ln["from"]) if ln.get("from") else 0
                ax.plot([i0 or 0, n + ext - 2], [yy, yy], color=col, lw=1.0,
                        ls=(0, (5, 3)), alpha=0.85, zorder=3)
                margin.append((yy, fill(ln.get("tag", "")), col))
            pj = ew.get("proj")
            if pj:
                i0 = idx_of(pj["from"])
                if i0 is not None:
                    ax.plot([i0, n + 1.2], [pj["px"] - basis, pj["to"] - basis],
                            color=RED, lw=1.3, ls=(0, (5, 3)), alpha=0.8, zorder=4)
                    ax.scatter([n + 1.2], [pj["to"] - basis], marker="v", s=44, color=RED, zorder=6)
            deg_st = {"major": (GOLD, 9.6, "bold"), "mid": (TEXT, 8.3, "normal"),
                      "minor": (BLU, 7.8, "normal")}
            pts = []
            for p in ew.get("pivots", []):
                i = idx_of(p["dt"])
                if i is None:
                    continue
                y = p["px"] - basis
                pts.append((i, y))
                col, fs, wt = deg_st.get(p.get("deg", "mid"), deg_st["mid"])
                txt = (p.get("tag", "") + " " + fmt(y)).strip()
                near = i > n * 0.88
                ha = p.get("ha", "right" if near else "center")
                dx = p.get("dx", -4 if ha == "right" else (3 if ha == "left" else 0))
                dy = p.get("dy", 9 if p.get("side", "H") == "H" else -16)
                ax.annotate(txt, (i, y), xytext=(dx, dy), textcoords="offset points", ha=ha,
                            fontsize=fs, color=col, weight=wt, zorder=8,
                            bbox=dict(boxstyle="round,pad=0.14", fc=PANEL, ec="none", alpha=0.78))
            if len(pts) >= 2:
                ax.plot([q[0] for q in pts], [q[1] for q in pts], color=GOLD, lw=1.5, alpha=0.95, zorder=5)
                ax.scatter([q[0] for q in pts], [q[1] for q in pts], s=30, facecolor=BG,
                           edgecolor=GOLD, linewidth=1.3, zorder=6)
        else:
            xs = [p[0] for p in piv]
            ys = [p[1] for p in piv]
            ax.plot(xs, ys, color=GOLD, linewidth=1.5, alpha=0.95, zorder=5)
            ax.scatter(xs, ys, s=34, facecolor=BG, edgecolor=GOLD, linewidth=1.4, zorder=6)

            kept_y = []
            for i, p, kind in reversed(piv[-12:]):
                if (len(kept_y) >= 8 or any(abs(p - q) < 0.05 * yr for q in kept_y)
                        or abs(p - last["c"]) < 0.03 * yr):
                    continue
                kept_y.append(p)
                up = kind == "H"
                near = i > n * 0.9
                ax.annotate(fmt(p), (i, p),
                            xytext=(-7 if near else 0, 10 if up else -14),
                            textcoords="offset points",
                            ha="right" if near else "center",
                            fontsize=7.2, color=MUT, zorder=7,
                            bbox=dict(boxstyle="round,pad=0.12", fc=PANEL,
                                      ec="none", alpha=0.75))

            if len(piv) >= 2:
                (i1, p1, _), (i2, p2, _) = piv[-2], piv[-1]
                span = abs(p2 - p1)
                if span >= 2 * dev:
                    hi_, lo_ = max(p1, p2), min(p1, p2)
                    up_leg = p2 > p1
                    lv = []
                    for r, lab in ((0.382, "38.2"), (0.5, "50.0"), (0.618, "61.8"), (0.786, "78.6")):
                        lvl = hi_ - r * span if up_leg else lo_ + r * span
                        lv.append((lab, lvl))
                        ax.plot([max(i1 - 6, 0), n + ext - 1], [lvl, lvl], color=ORG,
                                linewidth=0.8, linestyle=(0, (4, 3)), alpha=0.55)
                    if span >= 0.15 * yr:
                        margin += [(lvl, f"{lab}% {fmt(lvl)}", ORG) for lab, lvl in lv]
                    else:
                        lo_l = min(v for _, v in lv)
                        hi_l = max(v for _, v in lv)
                        margin.append(((lo_l + hi_l) / 2,
                                       f"Fib 38–79%  {fmt(lo_l)}–{fmt(hi_l)}", ORG))

        margin.append((last["c"], fmt(last["c"]), None))
        margin.sort(key=lambda m: -m[0])
        gap = (0.026 if ew else 0.032) * yr
        for k in range(1, len(margin)):
            y, t, c = margin[k]
            if y > margin[k - 1][0] - gap:
                margin[k] = (margin[k - 1][0] - gap, t, c)
        xt = n + (max(3.6, 36.0 * (n + ext + 2) / 1622.0) if ew else 1.2)
        for y, t, c in margin:
            if c is None:
                ax.text(xt, y, t, color=BG, fontsize=8.5, va="center", zorder=9,
                        bbox=dict(boxstyle="round,pad=0.28", fc=BLU, ec="none"))
            else:
                ax.text(xt, y, t, color=c, fontsize=7.0 if ew else 7.4, va="center", zorder=8,
                        bbox=dict(boxstyle="round,pad=0.16", fc=PANEL, ec="none", alpha=0.82))

        ax.axhline(last["c"], color=BLU, linewidth=0.9, linestyle=(0, (2, 2)), alpha=0.8)

        step = max(1, n // 9)
        ax.set_xticks(range(0, n, step))
        if has_time and ew:
            ax.set_xticklabels([_axis_dt(bars[i]) for i in range(0, n, step)])
        else:
            ax.set_xticklabels([_axis_date(bars[i]) for i in range(0, n, step)])
        ax.yaxis.tick_right()

        spot_txt = f" · สปอต = ฟิวเจอร์ส – {basis:.1f}" if basis else ""
        title = f"{inst['label']} — {tf}"
        if ew:
            sub = (f"ล่าสุด {fmt(last['c'])} ({_axis_date(last)} {last_d.year + 543}) · {n} บาร์"
                   + spot_txt + f" · เวฟโดย Qoder (อัปเดต {ew.get('updated', '')})")
        else:
            sub = (f"ล่าสุด {fmt(last['c'])} ({_axis_date(last)} {last_d.year + 543}) · {n} บาร์ · "
                   f"ZigZag ±{fmt(dev)} ({dev / last['c'] * 100:.2f}%) · {len(piv)} จุดกลับตัว" + spot_txt)
        fig.text(0.012, 0.972, title, fontsize=17, color=TEXT, weight="bold", va="top")
        fig.text(0.012, 0.934, sub, fontsize=9.5, color=MUT, va="top")
        fig.text(0.988, 0.972, tf, ha="right", va="top", fontsize=12, color=BG,
                 bbox=dict(boxstyle="round,pad=0.45", fc=GOLD, ec="none"))
        if ew:
            foot = ("COT AI · ป้ายเวฟ/โซน/ทริกเกอร์ = count โดย Qoder (มือ, data/ew_count.json) · "
                    "แท่งเทียน Yahoo อัตโนมัติ · ไม่ใช่คำแนะนำการลงทุน")
        else:
            foot = ("COT AI · กราฟอัตโนมัติจาก Yahoo (ZigZag + ไฟโบ) · ยังไม่นับ wave — "
                    "ขอ count เต็มได้ใน Qoder · ไม่ใช่คำแนะนำการลงทุน")
        fig.text(0.012, 0.018, foot, fontsize=8.3, color=DIM)

        today = date.today().isoformat()
        if out_path is None:
            out_path = EW_ROOT / today / f"{sym_key}_{tf}.png"
        out_path = Path(out_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(out_path, facecolor=BG)

    return {
        "symbol": sym_key,
        "tf": tf,
        "path": str(out_path),
        "bars": n,
        "last": round(last["c"], 4),
        "last_fut": round(last_fut, 4),
        "basis": basis,
        "last_date": last_d.strftime("%Y-%m-%d"),
        "dev": round(dev, 4) if dev else None,
        "pivots": [dict(bar=i, date=bars[i]["t"].strftime("%Y-%m-%d"),
                        price=round(p, 4), kind=k) for i, p, k in piv[-12:]] if not ew else [],
        "ew": bool(ew),
    }


def recent(days=10, limit=24):
    out = []
    cutoff = date.today() - timedelta(days=days)
    if EW_ROOT.exists():
        for p in EW_ROOT.glob("*/*.png"):
            try:
                d = date.fromisoformat(p.parent.name)
            except ValueError:
                continue
            if d < cutoff:
                continue
            sym, _, tf = p.stem.partition("_")
            if sym not in INSTRUMENTS or tf not in TFS:
                continue
            out.append(dict(symbol=sym, tf=tf, day=p.parent.name,
                            mtime=p.stat().st_mtime, path=str(p)))
    out.sort(key=lambda x: (x["mtime"],), reverse=True)
    return out[:limit]


if __name__ == "__main__":
    import sys
    sym = sys.argv[1] if len(sys.argv) > 1 else "GC"
    tf = sys.argv[2] if len(sys.argv) > 2 else "D1"
    print(json.dumps(render(sym, tf), ensure_ascii=False, indent=2))
