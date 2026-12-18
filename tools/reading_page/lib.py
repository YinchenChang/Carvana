"""（Carvana repo 版，2026-12-18 自 company-models markets/stock_pages/src/lib.py @ d3ac94c 逐字複製。）
五張 Nomics 閱讀頁的共用元件：SVG 圖、表格、頁面骨架、數字登錄。
只用標準函式庫。每個畫到頁面上的數字都經 reg() 登錄（頁、圖表代號、標籤、值、來源），供獨立核對。"""
import html, json, math

C = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
GRAY = "#9aa0a6"
LEDGER = []


def reg(page, fig, label, value, source):
    LEDGER.append({"page": page, "fig": fig, "label": label, "value": value, "source": source})
    return value


def esc(s):
    return html.escape(str(s), quote=True)


def _r(v, d):
    """四捨五入（逢五進位），避免 44.5 顯示成 44 這類銀行家捨入。"""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(round(float(v), 9))).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP))


def fmt(v, d=None):
    """數字顯示：大數加千分位，小數自動取位。"""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "—"
    if isinstance(v, str):
        return v
    a = abs(v)
    if d is None:
        d = 0 if a >= 100 else 1 if a >= 10 else 2 if a >= 1 else 3
    s = f"{_r(v, d):,.{d}f}"
    return "0" if s in ("-0", "-0.0", "-0.00", "-0.000") else s


def pct(v, d=0):
    return "—" if v is None else f"{_r(v * 100, d):.{d}f}%"


def nice_ticks(lo, hi, n=5):
    if hi <= lo:
        hi = lo + 1
    raw = (hi - lo) / n
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            step = m * mag
            break
    t0 = math.floor(lo / step) * step
    ticks = []
    t = t0
    while t <= hi + step * 0.999:
        ticks.append(round(t, 10))
        t += step
    return ticks


W, H = 860, 380
ML, MR, MT, MB = 62, 150, 34, 44


def _frame(ticks, ymap, unit, xlabels, xmap, log=False):
    o = []
    for t in ticks:
        y = ymap(t)
        o.append(f'<line x1="{ML}" x2="{W - MR}" y1="{y:.1f}" y2="{y:.1f}" class="grid{" zero" if t == 0 else ""}"/>')
        o.append(f'<text x="{ML - 8}" y="{y + 4:.1f}" class="tick" text-anchor="end">{t:,.10g}</text>')
    o.append(f'<text x="{ML - 50}" y="{MT - 16}" class="unit">{esc(unit)}</text>')
    step = max(1, math.ceil(len(xlabels) / 12))
    for i, lab in enumerate(xlabels):
        if i % step == 0:
            o.append(f'<text x="{xmap(i):.1f}" y="{H - MB + 18}" class="tick" text-anchor="middle">{esc(lab)}</text>')
    return o


def _spread(items, gap=14):
    """items: [(y, text, color)] 依 y 排序後推開，避免右側標籤重疊。"""
    items = sorted(items, key=lambda t: t[0])
    for i in range(1, len(items)):
        if items[i][0] - items[i - 1][0] < gap:
            items[i] = (items[i - 1][0] + gap, items[i][1], items[i][2])
    return items


def line_chart(xlabels, series, unit, log=False, ymin=None, ymax=None, ref=None, split=None):
    """series: [{name, y:[..None..], color?, dash?(bool), band?:(lo[],hi[]), label_pts?: [idx]}]
    ref: (值, 文字) 水平參考線；split: x 索引，其右側為預估（畫淡底）。"""
    global MR
    MR = 150
    vals = [v for s in series for v in s["y"] if v is not None]
    for s in series:
        if s.get("band"):
            vals += [v for arr in s["band"] for v in arr if v is not None]
    if ref:
        vals.append(ref[0])
    lo, hi = min(vals), max(vals)
    if log:
        lo, hi = math.log10(lo), math.log10(hi)
        ticks = list(range(math.floor(lo), math.ceil(hi) + 1))
        y0, y1 = ticks[0], ticks[-1]
        ymap = lambda v: MT + (H - MT - MB) * (1 - (math.log10(v) - y0) / (y1 - y0))
        tick_vals = [10 ** t for t in ticks]
    else:
        lo = min(lo, 0) if ymin is None else ymin
        hi = hi if ymax is None else ymax
        tick_vals = nice_ticks(lo, hi)
        y0, y1 = tick_vals[0], tick_vals[-1]
        ymap = lambda v: MT + (H - MT - MB) * (1 - (v - y0) / (y1 - y0))
    n = len(xlabels)
    xmap = lambda i: ML + (W - ML - MR) * (i + 0.5) / n
    o = [f'<svg viewBox="0 0 {W} {H}" role="img">']
    if split is not None:
        x = ML + (W - ML - MR) * split / n
        o.append(f'<rect x="{x:.1f}" y="{MT}" width="{W - MR - x:.1f}" height="{H - MT - MB}" class="fc"/>')
        o.append(f'<text x="{x + 6:.1f}" y="{MT + 13}" class="fcl">預估 →</text>')
    o += _frame(tick_vals, ymap, unit, xlabels, xmap)
    if ref:
        y = ymap(ref[0])
        o.append(f'<line x1="{ML}" x2="{W - MR}" y1="{y:.1f}" y2="{y:.1f}" class="ref"/>')
        o.append(f'<text x="{ML + 6}" y="{y - 5:.1f}" class="refl">{esc(ref[1])}</text>')
    ends = []
    for k, s in enumerate(series):
        col = s.get("color", C[k % 8])
        if s.get("band"):
            blo, bhi = s["band"]
            idx = [i for i in range(n) if blo[i] is not None and bhi[i] is not None]
            if idx:
                p = " ".join(f"{xmap(i):.1f},{ymap(bhi[i]):.1f}" for i in idx) + " " + " ".join(f"{xmap(i):.1f},{ymap(blo[i]):.1f}" for i in reversed(idx))
                o.append(f'<polygon points="{p}" fill="{col}" opacity="0.13"/>')
        pts = [(i, v) for i, v in enumerate(s["y"]) if v is not None]
        if not pts:
            continue
        d = " ".join(f"{'M' if j == 0 else 'L'}{xmap(i):.1f},{ymap(v):.1f}" for j, (i, v) in enumerate(pts))
        o.append(f'<path d="{d}" fill="none" stroke="{col}" stroke-width="2.2"{" stroke-dasharray=\"6 4\"" if s.get("dash") else ""}/>')
        for i, v in pts:
            tip = f"{s['name']}｜{xlabels[i]}｜{fmt(v)} {unit}"
            o.append(f'<circle cx="{xmap(i):.1f}" cy="{ymap(v):.1f}" r="4" fill="{col}" stroke="#fff" stroke-width="1.5" data-tip="{esc(tip)}"/>')
        for i in s.get("label_pts", []):
            v = s["y"][i]
            if v is not None:
                o.append(f'<text x="{xmap(i):.1f}" y="{ymap(v) - 9:.1f}" class="val" text-anchor="middle">{fmt(v)}</text>')
        li, lv = pts[-1]
        ends.append((ymap(lv) + 4, f"{s['name']} {fmt(lv)}", col))
    for y, t, col in _spread(ends):
        o.append(f'<circle cx="{W - MR + 10}" cy="{y - 4:.1f}" r="4" fill="{col}"/><text x="{W - MR + 18}" y="{y:.1f}" class="lab">{esc(t)}</text>')
    o.append("</svg>")
    return "\n".join(o)


def bar_chart(xlabels, series, unit, stacked=False, line=None, labels=True, split=None, ymin=None):
    """直條圖。series: [{name, y:[...], color?}]；stacked=True 為堆疊；line: {name, y} 疊一條同軸折線。"""
    global MR
    MR = 150 if (len(series) > 1 or line) else 24
    n = len(xlabels)
    if stacked:
        tops = [sum(max(s["y"][i] or 0, 0) for s in series) for i in range(n)]
        bots = [sum(min(s["y"][i] or 0, 0) for s in series) for i in range(n)]
    else:
        tops = [max((s["y"][i] or 0) for s in series) for i in range(n)]
        bots = [min((s["y"][i] or 0) for s in series) for i in range(n)]
    hi, lo = max(tops), min(min(bots), 0)
    if line:
        lv = [v for v in line["y"] if v is not None]
        hi, lo = max(hi, max(lv)), min(lo, min(lv))
    if ymin is not None:
        lo = ymin
    ticks = nice_ticks(lo, hi)
    y0, y1 = ticks[0], ticks[-1]
    ymap = lambda v: MT + (H - MT - MB) * (1 - (v - y0) / (y1 - y0))
    slot = (W - ML - MR) / n
    xmap = lambda i: ML + slot * (i + 0.5)
    o = [f'<svg viewBox="0 0 {W} {H}" role="img">']
    if split is not None:
        x = ML + slot * split
        o.append(f'<rect x="{x:.1f}" y="{MT}" width="{W - MR - x:.1f}" height="{H - MT - MB}" class="fc"/>')
        o.append(f'<text x="{x + 6:.1f}" y="{MT + 13}" class="fcl">預估 →</text>')
    o += _frame(ticks, ymap, unit, xlabels, xmap)
    bw = min(slot * 0.66, 64)
    for i in range(n):
        if stacked:
            pos = neg = 0
            for k, s in enumerate(series):
                v = s["y"][i]
                if not v:
                    continue
                col = s.get("color", C[k % 8])
                if v >= 0:
                    ya, yb = ymap(pos + v), ymap(pos); pos += v
                else:
                    ya, yb = ymap(neg), ymap(neg + v); neg += v
                h = max(yb - ya - 2, 1)
                tip = f"{s['name']}｜{xlabels[i]}｜{fmt(v)} {unit}"
                o.append(f'<rect x="{xmap(i) - bw / 2:.1f}" y="{ya + 1:.1f}" width="{bw:.1f}" height="{h:.1f}" rx="2" fill="{col}" data-tip="{esc(tip)}"/>')
            if labels:
                o.append(f'<text x="{xmap(i):.1f}" y="{ymap(pos) - 6:.1f}" class="val" text-anchor="middle">{fmt(pos + neg)}</text>')
        else:
            m = len(series)
            w1 = bw / m
            for k, s in enumerate(series):
                v = s["y"][i]
                if v is None:
                    continue
                col = s.get("color", C[k % 8])
                x = xmap(i) - bw / 2 + k * w1
                ya, yb = (ymap(v), ymap(0)) if v >= 0 else (ymap(0), ymap(v))
                tip = f"{s['name']}｜{xlabels[i]}｜{fmt(v)} {unit}"
                o.append(f'<rect x="{x + 1:.1f}" y="{ya:.1f}" width="{w1 - 2:.1f}" height="{max(yb - ya, 1):.1f}" rx="2" fill="{col}" data-tip="{esc(tip)}"/>')
                if labels and (m == 1 or n <= 6):
                    o.append(f'<text x="{x + w1 / 2:.1f}" y="{(ya - 6) if v >= 0 else (yb + 14):.1f}" class="val" text-anchor="middle">{fmt(v)}</text>')
    if line:
        col = line.get("color", "#191919")
        pts = [(i, v) for i, v in enumerate(line["y"]) if v is not None]
        d = " ".join(f"{'M' if j == 0 else 'L'}{xmap(i):.1f},{ymap(v):.1f}" for j, (i, v) in enumerate(pts))
        o.append(f'<path d="{d}" fill="none" stroke="{col}" stroke-width="2.2"/>')
        for i, v in pts:
            tip = f"{line['name']}｜{xlabels[i]}｜{fmt(v)} {unit}"
            o.append(f'<circle cx="{xmap(i):.1f}" cy="{ymap(v):.1f}" r="4" fill="{col}" stroke="#fff" stroke-width="1.5" data-tip="{esc(tip)}"/>')
    leg = [(s["name"], s.get("color", C[k % 8])) for k, s in enumerate(series)]
    if line:
        leg.append((line["name"] + "（線）", line.get("color", "#191919")))
    if len(leg) > 1:
        for j, (nm, col) in enumerate(leg):
            y = MT + 14 + j * 20
            o.append(f'<rect x="{W - MR + 8}" y="{y - 9}" width="10" height="10" rx="2" fill="{col}"/><text x="{W - MR + 23}" y="{y}" class="lab">{esc(nm)}</text>')
    o.append("</svg>")
    return "\n".join(o)


def hbar_chart(items, unit, color=None, ref=None, colors=None, lohi=None, ml=190):
    """橫條圖。items: [(名稱, 值)]；ref: (值, 文字) 垂直參考線；lohi: [(低, 高)] 區間鬚。"""
    n = len(items)
    rowh = 30
    h = MT + n * rowh + 44
    vals = [v for _, v in items] + ([ref[0]] if ref else [])
    if lohi:
        vals += [x for p in lohi if p for x in p if x is not None]
    lo, hi = min(min(vals), 0), max(vals)
    ticks = nice_ticks(lo, hi)
    x0, x1 = ticks[0], ticks[-1]
    xmap = lambda v: ml + (W - ml - 70) * (v - x0) / (x1 - x0)
    o = [f'<svg viewBox="0 0 {W} {h}" role="img">']
    for t in ticks:
        o.append(f'<line x1="{xmap(t):.1f}" x2="{xmap(t):.1f}" y1="{MT}" y2="{MT + n * rowh}" class="grid{" zero" if t == 0 else ""}"/>')
        o.append(f'<text x="{xmap(t):.1f}" y="{MT + n * rowh + 16}" class="tick" text-anchor="middle">{t:,.10g}</text>')
    o.append(f'<text x="{W - 70}" y="{MT + n * rowh + 36}" class="unit" text-anchor="end">單位：{esc(unit)}</text>')
    for i, (nm, v) in enumerate(items):
        y = MT + i * rowh + 5
        col = colors[i] if colors else (color or C[0])
        xa, xb = sorted((xmap(0), xmap(v)))
        o.append(f'<text x="{ml - 8}" y="{y + 14}" class="lab" text-anchor="end">{esc(nm)}</text>')
        o.append(f'<rect x="{xa:.1f}" y="{y}" width="{max(xb - xa, 1):.1f}" height="{rowh - 10}" rx="2" fill="{col}" data-tip="{esc(f"{nm}｜{fmt(v)} {unit}")}"/>')
        tx = xb + 6
        if lohi and lohi[i] and lohi[i][0] is not None:
            a, b = xmap(lohi[i][0]), xmap(lohi[i][1])
            o.append(f'<line x1="{a:.1f}" x2="{b:.1f}" y1="{y + 10}" y2="{y + 10}" stroke="#191919" stroke-width="1.5"/><line x1="{a:.1f}" x2="{a:.1f}" y1="{y + 5}" y2="{y + 15}" stroke="#191919" stroke-width="1.5"/><line x1="{b:.1f}" x2="{b:.1f}" y1="{y + 5}" y2="{y + 15}" stroke="#191919" stroke-width="1.5"/>')
            tx = max(tx, b + 6)
        if v >= 0:
            o.append(f'<text x="{tx:.1f}" y="{y + 14}" class="val">{fmt(v)}</text>')
        else:
            o.append(f'<text x="{xa - 6:.1f}" y="{y + 14}" class="val" text-anchor="end">{fmt(v)}</text>')
    if ref:
        x = xmap(ref[0])
        o.append(f'<line x1="{x:.1f}" x2="{x:.1f}" y1="{MT - 6}" y2="{MT + n * rowh}" class="ref"/><text x="{x + 5:.1f}" y="{MT - 10}" class="refl">{esc(ref[1])}</text>')
    o.append("</svg>")
    return "\n".join(o)


TAGS = {"Verified": "v", "Interested-party": "i", "Analogy": "a", "Assumed": "s", "Derived": "d"}


def tag(t):
    if not t:
        return ""
    k = next((v for key, v in TAGS.items() if key in t), "d")
    return f'<span class="tg tg-{k}">{esc(t)}</span>'


def table(headers, rows, num_from=1):
    o = ['<div class="tw"><table><thead><tr>']
    for j, hd in enumerate(headers):
        o.append(f'<th class="{"n" if j >= num_from else ""}">{hd}</th>')
    o.append("</tr></thead><tbody>")
    for r in rows:
        o.append("<tr>")
        for j, c in enumerate(r):
            cls = "n" if j >= num_from and not str(c).startswith("<span") else ""
            o.append(f'<td class="{cls}">{c if isinstance(c, str) else fmt(c)}</td>')
        o.append("</tr>")
    o.append("</tbody></table></div>")
    return "".join(o)


def card(cid, kind, title, takeaway, body, how, src):
    """一張圖卡或表卡：問句標題 → 一句讀法 → 圖或表 → 折疊的「怎麼算、資料哪來」。"""
    return f'''<section class="card" id="{cid}">
<div class="kind">{esc(kind)}</div><h2>{esc(title)}</h2>
<p class="take">{takeaway}</p>
{body}
<details><summary>怎麼算的、資料從哪來</summary><p>{how}</p><p class="src">來源：{src}</p></details>
</section>'''


CSS = """
:root{--ink:#191919;--ink2:#5f6368;--line:#e6e8eb;--bg:#f6f7f9;--accent:#0e3d7e}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.65 -apple-system,"Segoe UI","Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif}
.wrap{max-width:940px;margin:0 auto;padding:20px 16px 60px}
header h1{font-size:28px;margin:8px 0 2px}header .sub{color:var(--ink2);margin:0 0 14px}
.lead{background:#fff;border:1px solid var(--line);border-left:5px solid var(--accent);border-radius:10px;padding:14px 18px;margin:12px 0}
.lead h3{margin:0 0 6px;font-size:17px}.lead ol{margin:0;padding-left:22px}.lead li{margin:4px 0}
nav{display:flex;flex-wrap:wrap;gap:6px;margin:12px 0 4px}nav a{font-size:13.5px;text-decoration:none;color:var(--accent);background:#fff;border:1px solid var(--line);border-radius:999px;padding:3px 11px}
.tiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(165px,1fr));gap:10px;margin:14px 0}
.tile{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 14px}.tile .k{font-size:13px;color:var(--ink2)}.tile .v{font-size:25px;font-weight:650;line-height:1.25}.tile .u{font-size:13px;color:var(--ink2);font-weight:400}.tile .n{font-size:12.5px;color:var(--ink2)}
.card{background:#fff;border:1px solid var(--line);border-radius:12px;padding:16px 18px 12px;margin:16px 0}
.kind{font-size:12.5px;color:var(--accent);font-weight:650;letter-spacing:.04em}
.card h2{font-size:20px;margin:2px 0 4px;line-height:1.35}.take{margin:0 0 8px;color:#2b2f33}
.take b{background:#fff3c4;padding:0 3px;border-radius:3px;font-weight:650}
svg{width:100%;height:auto;display:block;overflow:visible}
.grid{stroke:#e9ebee;stroke-width:1}.grid.zero{stroke:#9aa0a6}.tick{font-size:12px;fill:#5f6368}.unit{font-size:12px;fill:#5f6368}
.lab{font-size:12.5px;fill:#191919}.val{font-size:12px;fill:#191919;font-weight:600;paint-order:stroke;stroke:#fff;stroke-width:3px}
.ref{stroke:#dc3c3d;stroke-width:1.5;stroke-dasharray:5 4}.refl{font-size:12px;fill:#b3261e}
.fc{fill:#f3f5f8}.fcl{font-size:11.5px;fill:#5f6368}
details{margin-top:8px;border-top:1px dashed var(--line);padding-top:6px}summary{cursor:pointer;color:var(--ink2);font-size:14px}details p{font-size:14px;color:#3c4043;margin:6px 0}.src{color:var(--ink2)}
.tw{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:14.5px}th,td{padding:6px 9px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}th{font-size:13px;color:var(--ink2);font-weight:600;background:#fafbfc;position:sticky;top:0}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.tg{font-size:11.5px;border-radius:4px;padding:1px 6px;white-space:nowrap;border:1px solid}.tg-v{color:#006c10;border-color:#9bd3a4;background:#eefaf0}.tg-i{color:#8a4b00;border-color:#f1cf9a;background:#fff6e6}.tg-a{color:#5b3bbf;border-color:#cdc2f3;background:#f4f1fe}.tg-s{color:#b3261e;border-color:#f0b4b0;background:#fdf0ef}.tg-d{color:#3c4043;border-color:#d5d8dc;background:#f4f5f6}
.good{color:#006c10;font-weight:600}.bad{color:#b3261e;font-weight:600}.warn{color:#8a4b00;font-weight:600}
footer{color:var(--ink2);font-size:13px;margin-top:26px}
#tip{position:fixed;pointer-events:none;background:#191919;color:#fff;font-size:12.5px;padding:5px 9px;border-radius:6px;display:none;z-index:9;max-width:320px}
@media(max-width:640px){.card h2{font-size:18px}.wrap{padding:12px 10px 40px}}
"""

JS = """
const tip=document.getElementById('tip');
document.addEventListener('mousemove',e=>{const t=e.target.closest('[data-tip]');if(!t){tip.style.display='none';return}
tip.textContent=t.dataset.tip;tip.style.display='block';tip.style.left=Math.min(e.clientX+12,innerWidth-330)+'px';tip.style.top=(e.clientY+14)+'px'});
"""


def page(title, sub, lead, tiles, cards, foot, navs):
    tl = "".join(f'<div class="tile"><div class="k">{esc(k)}</div><div class="v">{v} <span class="u">{esc(u)}</span></div><div class="n">{esc(n)}</div></div>' for k, v, u, n in tiles)
    nv = "".join(f'<a href="#{cid}">{esc(t)}</a>' for cid, t in navs)
    ld = "".join(f"<li>{x}</li>" for x in lead)
    return f'''<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)}</title><style>{CSS}</style></head><body><div class="wrap">
<header><h1>{esc(title)}</h1><p class="sub">{sub}</p></header>
<div class="lead"><h3>先講結論</h3><ol>{ld}</ol></div>
<div class="tiles">{tl}</div>
<nav>{nv}</nav>
{"".join(cards)}
<footer>{foot}</footer></div><div id="tip"></div><script>{JS}</script></body></html>'''


def write_ledger(path):
    json.dump(LEDGER, open(path, "w"), ensure_ascii=False, indent=1)
