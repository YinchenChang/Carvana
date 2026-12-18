#!/usr/bin/env python3
"""不經 Excel／LibreOffice 的計算器：照活頁簿裡的公式文字，用 Python 把整本算一遍（規則檔《範圍_AI供應鏈》第 28 條：計算由程式執行）。

定位（過渡工具）：現行模型的算式仍是建置程式寫出的「儲存格公式文字」。本程式讓這些算式由 repo 內的程式計算，
不再需要 LibreOffice；並逐格對照活頁簿裡 LibreOffice 存下的值，證明兩者相同。把算式改寫成「用名稱寫的算式表」
（Tokenomics repo docs/plan 的文字資料庫規格）是另一件事，逐模型進行；本程式是那之前的計算器，也是搬家驗收的對照工具。

用法：
  python3 tools/textdb/engine.py <檔.xlsx>            重算整本並與快取值逐格比對（相對誤差 ≤ 1e-9；文字逐字相同）
  python3 tools/textdb/engine.py <檔.xlsx> --show N    另列出前 N 個不一致
結束碼：0＝全部一致；1＝有不一致或不支援的寫法；2＝讀檔錯誤。

只實作 repo 內現行模型實際用到的函式（見 FUNCS）；遇到沒實作的函式會明確報「不支援」，不會猜。
本檔不含任何模型參數；所有數值都來自活頁簿。
"""
import argparse
import datetime
import math
import os
import re
import sys
import threading
from decimal import ROUND_HALF_UP, Decimal

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

EPOCH = datetime.date(1899, 12, 30)


class Err:
    __slots__ = ("code",)

    def __init__(self, code):
        self.code = code

    def __repr__(self):
        return self.code


E_VALUE, E_DIV, E_NA, E_NUM, E_REF, E_NAME = (Err(c) for c in ("#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#REF!", "#NAME?"))
UNDEFINED_NAMES = set()      # 公式用到、但活頁簿沒有定義的名稱（算成 #NAME?）


class Unsupported(Exception):
    pass


class DateNum(float):
    """日期序號。只用來決定寫回檔案時要不要套日期格式（與試算表「日期函式的結果自動顯示成日期」相同）；數值行為與 float 相同。"""
    __slots__ = ()


class Rng:
    """對一塊儲存格的參照（延後取值）。"""
    __slots__ = ("wb", "sheet", "c1", "r1", "c2", "r2")

    def __init__(self, wb, sheet, c1, r1, c2, r2):
        self.wb, self.sheet, self.c1, self.r1, self.c2, self.r2 = wb, sheet, c1, r1, c2, r2

    def rows(self):
        g = self.wb.get
        return [[g(self.sheet, c, r) for c in range(self.c1, self.c2 + 1)] for r in range(self.r1, self.r2 + 1)]

    @property
    def single(self):
        return self.c1 == self.c2 and self.r1 == self.r2


def serial(d):
    if isinstance(d, datetime.datetime):
        return DateNum((d.date() - EPOCH).days + (d.hour * 3600 + d.minute * 60 + d.second) / 86400.0)
    return DateNum((d - EPOCH).days)


def from_serial(x):
    return EPOCH + datetime.timedelta(days=int(math.floor(x)))


# ---------------------------------------------------------------- 型別轉換
def scalar(v, ctx=None):
    """把參照或陣列化成單一值（隱含交集）。"""
    if isinstance(v, Rng):
        if v.single:
            return v.wb.get(v.sheet, v.c1, v.r1)
        if ctx is not None:
            sh, col, row = ctx
            if v.c1 == v.c2 and v.r1 <= row <= v.r2:
                return v.wb.get(v.sheet, v.c1, row)
            if v.r1 == v.r2 and v.c1 <= col <= v.c2:
                return v.wb.get(v.sheet, col, v.r1)
        return E_VALUE
    if isinstance(v, list):
        return v[0][0]
    return v


def num(v):
    """算術用的數值；轉不了回傳 Err。"""
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, DateNum):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return 0.0
    if isinstance(v, Err):
        return v
    if isinstance(v, str):
        s = v.strip()
        try:
            return float(s)
        except ValueError:
            if s.endswith("%"):
                try:
                    return float(s[:-1]) / 100
                except ValueError:
                    pass
            return E_VALUE
    return E_VALUE


def gen(x):
    """數值轉文字（通用格式；最多 15 位有效數字）。"""
    if x == 0:
        return "0"
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    s = format(x, ".15g")
    if "e" in s:
        m, e = s.split("e")
        s = m + "E" + ("+" if int(e) >= 0 else "-") + f"{abs(int(e)):02d}"
    return s


def text(v):
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return gen(float(v))
    if v is None:
        return ""
    return v


def truth(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if v is None:
        return False
    if isinstance(v, Err):
        return v
    if isinstance(v, str):
        u = v.upper()
        if u == "TRUE":
            return True
        if u == "FALSE":
            return False
    return E_VALUE


E48 = 1.0 / (16777216.0 * 16777216.0)


def approx_eq(a, b):
    if a == b:
        return True
    d = abs(a - b)
    if not math.isfinite(d):
        return False
    return d < abs(a) * E48 and d < abs(b) * E48


def approx_add(a, b):
    if ((a < 0 and b > 0) or (a > 0 and b < 0)) and approx_eq(a, -b):
        return 0.0
    return a + b


def rank_type(v):
    if isinstance(v, Err):
        return 3
    if isinstance(v, bool):
        return 2
    if isinstance(v, str):
        return 1
    return 0


def compare(a, b):
    """-1／0／1；空白依對方型別化成 0 或空字串。"""
    if a is None:
        a = "" if isinstance(b, str) else (False if isinstance(b, bool) else 0.0)
    if b is None:
        b = "" if isinstance(a, str) else (False if isinstance(a, bool) else 0.0)
    ta, tb = rank_type(a), rank_type(b)
    if ta != tb:
        return -1 if ta < tb else 1
    if ta == 1:
        a, b = a.lower(), b.lower()
    elif ta == 0 and approx_eq(float(a), float(b)):
        return 0
    return -1 if a < b else (1 if a > b else 0)


def rnd(x, n):
    """四捨五入（遠離零），先收斂到 15 位有效數字以避開二進位誤差。"""
    if x == 0 or not math.isfinite(x):
        return x
    d = Decimal(repr(float(format(x, ".15g"))))
    q = Decimal(1).scaleb(-n)
    return float(d.quantize(q, rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- 數字格式（TEXT）
def _fmt_section(x, sec):
    """單一區段的數字格式：支援 0 # , . % 與前後綴文字。"""
    m = re.search(r"[0#][0#,]*(?:\.[0#]+)?", sec)
    if not m:
        return re.sub(r'[\\"]', "", sec)
    pre, core, post = sec[:m.start()], m.group(0), sec[m.end():]
    if "%" in sec:
        x = x * 100
    ip, _, dp = core.partition(".")
    nd = len(dp)
    nopt = len(dp) - len(dp.rstrip("#"))
    v = rnd(abs(x), nd)
    s = f"{Decimal(format(v, '.15g')):.{nd}f}"      # 最多 15 位有效數字，其後補 0（與試算表相同）
    si, _, sd = s.partition(".")
    for _ in range(nopt):
        if sd.endswith("0"):
            sd = sd[:-1]
    minint = ip.replace(",", "").count("0")
    si = si.lstrip("0").rjust(minint, "0") if minint else si.lstrip("0")
    if "," in ip and si:
        si = f"{int(si):,}".rjust(minint, "0")
    out = si + ("." + sd if sd else ("." if nd and not nopt else ""))
    return re.sub(r'[\\"]', "", pre) + out + re.sub(r'[\\"]', "", post)


def fmt_number(x, f):
    if f == "@":
        return gen(x)
    low = f.lower()
    if "yy" in low or ("mm" in low and "d" in low):
        d = from_serial(x)
        out = low.replace("yyyy", f"{d.year:04d}").replace("yy", f"{d.year % 100:02d}")
        out = out.replace("mm", f"{d.month:02d}").replace("dd", f"{d.day:02d}")
        return out
    secs = f.split(";")
    if x > 0 or len(secs) == 1:
        s = _fmt_section(x, secs[0])
        if len(secs) == 1 and x < 0 and rnd_nonzero(x, secs[0]):
            s = "-" + s
        return s
    if x < 0:
        return _fmt_section(x, secs[1])
    return _fmt_section(x, secs[2] if len(secs) > 2 else secs[0])


def rnd_nonzero(x, sec):
    m = re.search(r"[0#][0#,]*(?:\.([0#]+))?", sec)
    nd = len(m.group(1)) if m and m.group(1) else 0
    return rnd(abs(x) * (100 if "%" in sec else 1), nd) != 0


# ---------------------------------------------------------------- 函式
def flat(args, ctx, keep_blank=False):
    """把參數攤平成 (值, 是否直接給的純量) 清單。"""
    for a in args:
        if isinstance(a, Rng):
            for row in a.rows():
                for v in row:
                    if v is not None or keep_blank:
                        yield v, False
        elif isinstance(a, list):
            for row in a:
                for v in row:
                    yield v, False
        else:
            yield a, True


def nums(args, ctx):
    """統計函式取數：範圍內只收數值；直接給的純量會轉成數值。錯誤值回傳 Err。"""
    out = []
    for v, direct in flat(args, ctx):
        if isinstance(v, Err):
            return v
        if isinstance(v, bool):
            if direct:
                out.append(1.0 if v else 0.0)
        elif isinstance(v, (int, float)):
            out.append(v if isinstance(v, DateNum) else float(v))
        elif direct and v is not None:
            n = num(v)
            if isinstance(n, Err):
                return n
            out.append(n)
    return out


def arr2d(a):
    if isinstance(a, Rng):
        return a.rows()
    if isinstance(a, list):
        return a
    return [[a]]


def crit(c):
    """SUMIFS／COUNTIF 的條件 → 判斷函式。"""
    if isinstance(c, str):
        m = re.match(r"^(<>|<=|>=|=|<|>)(.*)$", c)
        op, rhs = (m.group(1), m.group(2)) if m else ("=", c)
        try:
            rv = float(rhs)
        except ValueError:
            rv = rhs
        if isinstance(rv, float):
            eq = lambda v: (isinstance(v, (int, float)) and not isinstance(v, bool) and v == rv) or (isinstance(v, str) and v.strip() == rhs.strip())
            ops = {"=": eq,
                   "<>": lambda v: not eq(v),
                   "<": lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and v < rv,
                   "<=": lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and v <= rv,
                   ">": lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and v > rv,
                   ">=": lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and v >= rv}
            return ops[op]
        if any(ch in rv for ch in "*?"):
            rx = re.compile("^" + re.escape(rv).replace(r"\*", ".*").replace(r"\?", ".") + "$", re.I | re.S)
            hit = lambda v: isinstance(v, str) and bool(rx.match(v))
        else:
            hit = lambda v: (isinstance(v, str) and v.lower() == rv.lower()) or (rv == "" and v is None)
        return hit if op == "=" else (lambda v: not hit(v))
    if c is None:
        return lambda v: v is None or v == 0
    if isinstance(c, bool):
        return lambda v: v is c
    return lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and v == c


def percentile(xs, p):
    xs = sorted(xs)
    if not xs or p < 0 or p > 1:
        return E_NUM
    k = (len(xs) - 1) * p
    f = math.floor(k)
    c = min(f + 1, len(xs) - 1)
    return xs[f] + (xs[c] - xs[f]) * (k - f)


def linfit(ys, xs):
    n = len(xs)
    if n != len(ys) or n < 2:
        return None
    mx, my = sum(xs) / n, sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    syy = sum((y - my) ** 2 for y in ys)
    return mx, my, sxx, sxy, syy


def pairs(a, b):
    """兩個同形狀範圍取成對數值（任一非數值則該對略過）。"""
    A, B = [v for r in arr2d(a) for v in r], [v for r in arr2d(b) for v in r]
    ys, xs = [], []
    for y, x in zip(A, B):
        if isinstance(y, (int, float)) and isinstance(x, (int, float)) and not isinstance(y, bool) and not isinstance(x, bool):
            ys.append(float(y)); xs.append(float(x))
    return ys, xs


def networkdays(a, b, holidays=()):
    a, b = int(math.floor(a)), int(math.floor(b))
    sign = 1
    if a > b:
        a, b, sign = b, a, -1
    hol = {int(math.floor(h)) for h in holidays}
    n = 0
    d = from_serial(a)
    for i in range(b - a + 1):
        if (d + datetime.timedelta(days=i)).weekday() < 5 and (a + i) not in hol:
            n += 1
    return float(sign * n)


def f_networkdays(ctx, a, b, hol=None):
    x, y = num(scalar(a, ctx)), num(scalar(b, ctx))
    e = first_err((x, y))
    if e:
        return e
    hs = [] if hol is None else nums([hol], ctx)
    if isinstance(hs, Err):
        return hs
    return networkdays(x, y, hs)


def edate(s, m):
    d = from_serial(s)
    y, mo = divmod(d.month - 1 + int(m), 12)
    y += d.year
    mo += 1
    dim = [31, 29 if (y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)) else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mo - 1]
    return float(serial(datetime.date(y, mo, min(d.day, dim))))      # EDATE 的結果是一般數值（試算表不會自動套日期格式）


def datevalue(s):
    m = re.match(r"^\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s*$", s) if isinstance(s, str) else None
    if not m:
        return E_VALUE
    try:
        return serial(datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))))
    except ValueError:
        return E_VALUE


def first_err(vals):
    for v in vals:
        if isinstance(v, Err):
            return v
    return None


def N1(f):
    """單一數值參數的函式包裝。"""
    def g(ctx, a):
        x = num(scalar(a, ctx))
        if isinstance(x, Err):
            return x
        try:
            return f(x)
        except (ValueError, OverflowError, ZeroDivisionError):
            return E_NUM
    return g


def f_sum(ctx, *a):
    xs = nums(a, ctx)
    return xs if isinstance(xs, Err) else math.fsum(xs)


def f_agg(fn, empty=0.0):
    def g(ctx, *a):
        xs = nums(a, ctx)
        if isinstance(xs, Err):
            return xs
        return fn(xs) if xs else empty
    return g


def f_median(xs):
    xs = sorted(xs)
    n = len(xs)
    return xs[n // 2] if n % 2 else (xs[n // 2 - 1] + xs[n // 2]) / 2


def f_count(ctx, *a):
    n = 0
    for v, direct in flat(a, ctx):
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            n += 1
        elif direct and (isinstance(v, bool) or (isinstance(v, str) and not isinstance(num(v), Err))):
            n += 1
    return float(n)


def f_counta(ctx, *a):
    return float(sum(1 for v, d in flat(a, ctx) if v is not None))


def f_and(ctx, *a):
    res = True
    for v, direct in flat(a, ctx):
        if isinstance(v, str) and not direct:
            continue
        t = truth(v)
        if isinstance(t, Err):
            return t
        res = res and t
    return res


def f_or(ctx, *a):
    res = False
    for v, direct in flat(a, ctx):
        if isinstance(v, str) and not direct:
            continue
        t = truth(v)
        if isinstance(t, Err):
            return t
        res = res or t
    return res


def f_sumproduct(ctx, *a):
    mats = [arr2d(x) for x in a]
    h, w = len(mats[0]), len(mats[0][0])
    for m in mats:
        if len(m) != h or len(m[0]) != w:
            return E_VALUE
    tot = []
    for i in range(h):
        for j in range(w):
            p = 1.0
            for m in mats:
                v = m[i][j]
                if isinstance(v, Err):
                    return v
                p *= float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
            tot.append(p)
    return math.fsum(tot)


def f_index(ctx, a, r=None, c=None):
    m = arr2d(a)
    r = None if r is None else scalar(r, ctx)
    c = None if c is None else scalar(c, ctx)
    for x in (r, c):
        if isinstance(x, Err):
            return x
    r = 0 if r is None else int(num(r))
    c = 0 if c is None else int(num(c))
    h, w = len(m), len(m[0])
    if r == 0 and c == 0:
        return a if isinstance(a, (Rng, list)) else m
    if c == 0 and (h == 1 or w == 1) and r > 0:      # 一維：單一索引沿著向量走
        if h == 1:
            r, c = 1, r
        else:
            c = 1
    if r == 0 and h == 1:
        r = 1
    if c == 0 and w == 1:
        c = 1
    if not (1 <= r <= h and 1 <= c <= w):
        return E_REF
    if isinstance(a, Rng):
        return Rng(a.wb, a.sheet, a.c1 + c - 1, a.r1 + r - 1, a.c1 + c - 1, a.r1 + r - 1)
    return m[r - 1][c - 1]


def f_match(ctx, x, a, t=1):
    if is_multi(x):
        return [[f_match(ctx, v, a, t) for v in row] for row in arr2d(x)]
    x = scalar(x, ctx)
    if isinstance(x, Err):
        return x
    vals = [v for row in arr2d(a) for v in row]
    t = num(scalar(t, ctx))
    if t == 0:
        if isinstance(x, str) and any(ch in x for ch in "*?"):
            rx = re.compile("^" + re.escape(x).replace(r"\*", ".*").replace(r"\?", ".") + "$", re.I | re.S)
            for i, v in enumerate(vals):
                if isinstance(v, str) and rx.match(v):
                    return float(i + 1)
            return E_NA
        for i, v in enumerate(vals):
            if v is not None and rank_type(v) == rank_type(x) and compare(v, x) == 0:
                return float(i + 1)
        return E_NA
    best = None
    for i, v in enumerate(vals):
        if v is None or rank_type(v) != rank_type(x):
            continue
        c = compare(v, x)
        if (t > 0 and c <= 0) or (t < 0 and c >= 0):
            best = i
        else:
            break
    return E_NA if best is None else float(best + 1)


def f_ifs(kind):
    def g(ctx, *a):
        k0 = 1 if kind == "sum" else 0
        cidx = [i for i in range(k0 + 1, len(a), 2) if is_multi(a[i])]
        if cidx:      # 條件是陣列：逐格各算一次（SUMPRODUCT 內的寫法）
            shape = arr2d(a[cidx[0]])
            return [[g(ctx, *[(arr2d(x)[i][j] if n in cidx else x) for n, x in enumerate(a)]) for j in range(len(shape[0]))]
                    for i in range(len(shape))]
        if kind == "sum":
            target, rest = arr2d(a[0]), a[1:]
        else:
            target, rest = None, a
        conds = [(arr2d(rest[i]), crit(scalar(rest[i + 1], ctx))) for i in range(0, len(rest), 2)]
        h, w = len(conds[0][0]), len(conds[0][0][0])
        tot, n = [], 0
        for i in range(h):
            for j in range(w):
                if all(f(m[i][j]) for m, f in conds):
                    n += 1
                    if target is not None:
                        v = target[i][j]
                        if isinstance(v, Err):
                            return v
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            tot.append(float(v))
        return math.fsum(tot) if kind == "sum" else float(n)
    return g


def f_countif(ctx, a, c):
    if is_multi(c):
        return [[f_countif(ctx, a, v) for v in row] for row in arr2d(c)]
    f = crit(scalar(c, ctx))
    return float(sum(1 for row in arr2d(a) for v in row if f(v)))


def f_rank(ctx, x, a, order=0):
    x = num(scalar(x, ctx))
    xs = nums([a], ctx)
    if isinstance(x, Err):
        return x
    if isinstance(xs, Err):
        return xs
    if x not in xs:
        return E_NA
    o = num(scalar(order, ctx))
    return float(1 + sum(1 for v in xs if (v > x if o == 0 else v < x)))


def f_large(ctx, a, k):
    xs = nums([a], ctx)
    k = num(scalar(k, ctx))
    if isinstance(xs, Err):
        return xs
    k = int(math.ceil(k)) if not isinstance(k, Err) else 0
    if not 1 <= k <= len(xs):
        return E_NUM
    return sorted(xs, reverse=True)[k - 1]


def f_percentile(ctx, a, p):
    xs = nums([a], ctx)
    p = num(scalar(p, ctx))
    if isinstance(xs, Err):
        return xs
    return percentile(xs, p)


def f_quartile(ctx, a, q):
    xs = nums([a], ctx)
    q = num(scalar(q, ctx))
    if isinstance(xs, Err):
        return xs
    return percentile(xs, q / 4)


def f_percentrank(ctx, a, x, sig=3):
    xs = nums([a], ctx)
    x = num(scalar(x, ctx))
    if isinstance(xs, Err):
        return xs
    if isinstance(x, Err):
        return x
    xs = sorted(xs)
    n = len(xs)
    if n == 0 or x < xs[0] or x > xs[-1]:
        return E_NA
    if n == 1:
        return 1.0
    below = sum(1 for v in xs if v < x)
    if x in xs:
        r = below / (n - 1)
    else:
        lo, hi = xs[below - 1], xs[below]
        r = (below - 1 + (x - lo) / (hi - lo)) / (n - 1)
    s = int(num(scalar(sig, ctx)))
    if r <= 0:
        return 0.0
    return rnd(r, s - 1 - int(math.floor(math.log10(r))))      # 與 LibreOffice 相同：取 s 位有效數字（四捨五入）


def f_text(ctx, v, f):
    v, f = scalar(v, ctx), scalar(f, ctx)
    if isinstance(v, Err):
        return v
    if isinstance(v, str):
        n = num(v)
        if isinstance(n, Err):
            return v
        v = n
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    return fmt_number(0.0 if v is None else float(v), text(f))


def f_round(mode):
    def g(ctx, x, n=0):
        x, n = num(scalar(x, ctx)), num(scalar(n, ctx))
        for v in (x, n):
            if isinstance(v, Err):
                return v
        n = int(n)
        if mode == "half":
            return rnd(x, n)
        d = Decimal(repr(float(format(x, ".15g")))).scaleb(n)
        i = d.to_integral_value(rounding="ROUND_UP")
        return float(i.scaleb(-n))
    return g


def f_n(ctx, v):
    v = scalar(v, ctx)
    if isinstance(v, Err):
        return v
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


def f_isnumber(ctx, v):
    v = scalar(v, ctx)
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def f_date(ctx, y, m, d):
    y, m, d = (num(scalar(v, ctx)) for v in (y, m, d))
    e = first_err((y, m, d))
    if e:
        return e
    yy, mm = divmod(int(m) - 1, 12)
    return DateNum(serial(datetime.date(int(y) + yy, mm + 1, 1)) + int(d) - 1)


def f_str(fn, nargs_num=()):
    def g(ctx, *a):
        vals = [scalar(v, ctx) for v in a]
        e = first_err(vals)
        if e:
            return e
        vals = [int(num(v)) if i in nargs_num else text(v) for i, v in enumerate(vals)]
        return fn(*vals)
    return g


def _find(case):
    def g(needle, hay, start=1):
        h, n = (hay, needle) if case else (hay.lower(), needle.lower())
        i = h.find(n, start - 1)
        return E_VALUE if i < 0 else float(i + 1)
    return g


def f_rowcol(which):
    def g(ctx, a=None):
        if a is None:
            return float(ctx[2] if which == "r" else ctx[1])
        if isinstance(a, Rng):
            if a.single:
                return float(a.r1 if which == "r" else a.c1)
            return [[float(r if which == "r" else c) for c in range(a.c1, a.c2 + 1)] for r in range(a.r1, a.r2 + 1)]
        return E_VALUE
    return g


def f_fit(which):
    def g(ctx, ys, xs):
        y, x = pairs(ys, xs)
        s = linfit(y, x)
        if s is None or s[2] == 0:
            return E_DIV
        mx, my, sxx, sxy, syy = s
        if which == "slope":
            return sxy / sxx
        if which == "intercept":
            return my - sxy / sxx * mx
        return E_DIV if syy == 0 else sxy * sxy / (sxx * syy)
    return g


def f_log(ctx, x, b=10.0):
    x, b = num(scalar(x, ctx)), num(scalar(b, ctx))
    e = first_err((x, b))
    if e:
        return e
    if x <= 0 or b <= 0:
        return E_NUM
    return math.log(x) / math.log(b)


def f_isformula(a):
    if not isinstance(a, Rng):
        return E_VALUE
    isf = lambda c, r: isinstance(a.wb.cells.get((a.sheet, c, r)), tuple)
    if a.single:
        return isf(a.c1, a.r1)
    return [[isf(c, r) for c in range(a.c1, a.c2 + 1)] for r in range(a.r1, a.r2 + 1)]


def f_ceilfloor(up):
    def g(ctx, x, sig=1.0):
        x, sig = num(scalar(x, ctx)), num(scalar(sig, ctx))
        e = first_err((x, sig))
        if e:
            return e
        if sig == 0:
            return 0.0
        q = float(format(x / sig, ".15g"))      # 先收斂到 15 位有效數字，避開 2.0000000000000004 這類誤差
        return (math.ceil(q) if up else math.floor(q)) * sig
    return g


def f_power(ctx, a, b):
    return binop("^", scalar(a, ctx), scalar(b, ctx))


def f_irr(ctx, a, guess=None):
    """IRR（Carvana repo 新增，2026-12-18）：對齊 LibreOffice ScIRR——牛頓法，起點 0.1（或 guess），
    步長小於 1e-7 即停、最多 20 次；範圍內只取數值格（文字與空格略過）。"""
    xs = nums((a,), ctx)
    if isinstance(xs, Err):
        return xs
    x = 0.1 if guess is None else num(scalar(guess, ctx))
    if isinstance(x, Err):
        return x
    eps, it = 1.0, 0
    while eps > 1e-7 and it < 20:
        nom = math.fsum(v / (1 + x) ** i for i, v in enumerate(xs))
        den = math.fsum(-i * v / (1 + x) ** (i + 1) for i, v in enumerate(xs))
        if den == 0:
            return E_NUM
        nx = x - nom / den
        eps = abs(nx - x); x = nx; it += 1
    return x if eps <= 1e-7 else E_NUM


FUNCS = {
    "SUM": f_sum, "MAX": f_agg(max), "MIN": f_agg(min), "AVERAGE": f_agg(lambda xs: math.fsum(xs) / len(xs), E_DIV),
    "MEDIAN": f_agg(f_median, E_NUM), "COUNT": f_count, "COUNTA": f_counta, "AND": f_and, "OR": f_or,
    "NOT": lambda ctx, a: (lambda t: t if isinstance(t, Err) else (not t))(truth(scalar(a, ctx))),
    "SUMPRODUCT": f_sumproduct, "INDEX": f_index, "MATCH": f_match, "SUMIFS": f_ifs("sum"), "COUNTIFS": f_ifs("count"),
    "COUNTIF": f_countif, "RANK": f_rank, "LARGE": f_large, "PERCENTILE": f_percentile, "QUARTILE": f_quartile,
    "PERCENTRANK": f_percentrank, "TEXT": f_text, "ROUND": f_round("half"), "ROUNDUP": f_round("up"), "N": f_n,
    "ISNUMBER": f_isnumber, "ISBLANK": lambda ctx, a: scalar(a, ctx) is None,
    "ISERROR": lambda ctx, a: isinstance(scalar(a, ctx), Err),
    "ABS": N1(abs), "LN": N1(math.log), "EXP": N1(math.exp), "SQRT": N1(math.sqrt), "INT": N1(lambda x: float(math.floor(x))),
    "SIGN": N1(lambda x: float((x > 0) - (x < 0))), "YEAR": N1(lambda x: float(from_serial(x).year)),
    "LOG": f_log, "POWER": f_power, "DATE": f_date,
    "EDATE": lambda ctx, s, m: (lambda a, b: first_err((a, b)) or edate(a, b))(num(scalar(s, ctx)), num(scalar(m, ctx))),
    "DATEVALUE": lambda ctx, s: datevalue(scalar(s, ctx)),
    "NETWORKDAYS": f_networkdays,
    "LEFT": f_str(lambda s, n=1: s[:n], (1,)), "RIGHT": f_str(lambda s, n=1: s[-n:] if n else "", (1,)),
    "MID": f_str(lambda s, a, n: s[a - 1:a - 1 + n], (1, 2)), "LEN": f_str(lambda s: float(len(s))),
    "FIND": f_str(_find(True), (2,)), "SEARCH": f_str(_find(False), (2,)),
    "SUBSTITUTE": f_str(lambda s, a, b: s.replace(a, b)),
    "ROW": f_rowcol("r"), "COLUMN": f_rowcol("c"),
    "ROWS": lambda ctx, a: float(len(arr2d(a))),
    "SLOPE": f_fit("slope"), "INTERCEPT": f_fit("intercept"), "RSQ": f_fit("rsq"),
    "TRIM": f_str(lambda s: " ".join(s.split(" ")).strip() if "  " not in s else re.sub(" +", " ", s).strip()),
    "_XLFN.ISFORMULA": lambda ctx, a: f_isformula(a),
    "ISFORMULA": lambda ctx, a: f_isformula(a),
    "CEILING": f_ceilfloor(True), "FLOOR": f_ceilfloor(False),
    "ISTEXT": lambda ctx, a: isinstance(scalar(a, ctx), str),
    "VALUE": lambda ctx, a: (lambda v: v if isinstance(v, Err) else num(v))(scalar(a, ctx)),
    "IRR": f_irr, "TRUE": lambda ctx: True, "FALSE": lambda ctx: False, "NA": lambda ctx: E_NA,
}
LAZY = {"IF", "IFERROR", "CHOOSE"}
# 只吃單一值的函式：參數是多格範圍或陣列時逐格套用（SUMPRODUCT 內的寫法）
SCALAR_FUNCS = {"ABS", "LN", "EXP", "SQRT", "INT", "SIGN", "YEAR", "ISNUMBER", "ISBLANK", "ISERROR", "N", "ROUND", "ROUNDUP", "TEXT",
                "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "SUBSTITUTE", "NOT", "LOG", "POWER", "DATE", "EDATE", "DATEVALUE",
                "CEILING", "FLOOR", "ISTEXT", "TRIM", "VALUE"}


def broadcast(f, ctx, args):
    mats = [arr2d(a) if is_multi(a) else None for a in args]
    h = max(len(m) for m in mats if m is not None)
    w = max(len(m[0]) for m in mats if m is not None)

    def at(k, i, j):
        m = mats[k]
        if m is None:
            return args[k]
        return m[i if len(m) > 1 else 0][j if len(m[0]) > 1 else 0]
    return [[f(ctx, *[at(k, i, j) for k in range(len(args))]) for j in range(w)] for i in range(h)]


# ---------------------------------------------------------------- 運算子
def binop(op, a, b):
    if op == "&":
        for v in (a, b):
            if isinstance(v, Err):
                return v
        return text(a) + text(b)
    if op in ("=", "<>", "<", "<=", ">", ">="):
        for v in (a, b):
            if isinstance(v, Err):
                return v
        c = compare(a, b)
        return {"=": c == 0, "<>": c != 0, "<": c < 0, "<=": c <= 0, ">": c > 0, ">=": c >= 0}[op]
    x, y = num(a), num(b)
    if isinstance(x, Err):
        return x
    if isinstance(y, Err):
        return y
    try:
        r = _arith(op, x, y)
    except (OverflowError, ZeroDivisionError, ValueError):
        return E_NUM
    if isinstance(r, float) and (r != r or r in (float("inf"), float("-inf"))):
        return E_NUM      # 溢位成無限大或非數字：與試算表相同，當場變成 #NUM!，相依格會跟著是錯誤值
    return r


def _arith(op, x, y):
    if op == "+":
        r = approx_add(x, y)
        return DateNum(r) if isinstance(x, DateNum) != isinstance(y, DateNum) else r
    if op == "-":
        r = approx_add(x, -y)
        return DateNum(r) if isinstance(x, DateNum) and not isinstance(y, DateNum) else r
    if op == "*":
        return x * y
    if op == "/":
        return E_DIV if y == 0 else x / y
    if op == "^":
        if x == 0 and y < 0:
            return E_DIV
        r = x ** y
        return E_NUM if isinstance(r, complex) else r
    raise Unsupported(op)


def elementwise(op, a, b, ctx):
    """運算元有多格範圍或陣列時逐格運算（SUMPRODUCT 內的寫法）。"""
    A, B = arr2d(a), arr2d(b)
    h, w = max(len(A), len(B)), max(len(A[0]), len(B[0]))

    def at(m, i, j):
        return m[i if len(m) > 1 else 0][j if len(m[0]) > 1 else 0]
    return [[binop(op, at(A, i, j), at(B, i, j)) for j in range(w)] for i in range(h)]


def is_multi(v):
    return (isinstance(v, Rng) and not v.single) or isinstance(v, list)


# ---------------------------------------------------------------- 解析
TOK = re.compile(r"""
    (?P<ws>\s+)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<ref>(?:'(?:[^']|'')+'|[A-Za-z_一-鿿][A-Za-z0-9_.一-鿿]*)!\$?[A-Za-z]{1,3}\$?\d+(?::(?:(?:'(?:[^']|'')+'|[A-Za-z_一-鿿][A-Za-z0-9_.一-鿿]*)!)?\$?[A-Za-z]{1,3}\$?\d+)?
          |(?:'(?:[^']|'')+'|[A-Za-z_一-鿿][A-Za-z0-9_.一-鿿]*)!\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}
          |\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+
          |\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![A-Za-z0-9_(])
          |\$[A-Za-z]{1,3}\$?\d+|[A-Za-z]{1,3}\$\d+)
  | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<name>[A-Za-z_\\一-鿿][A-Za-z0-9_.\\一-鿿]*)
  | (?P<op><>|<=|>=|[-+*/^&=<>%(),{};])
""", re.X)
CELL = re.compile(r"^([A-Za-z]{1,3})(\d+)$")


def tokenize(s):
    out, i = [], 0
    while i < len(s):
        m = TOK.match(s, i)
        if not m:
            raise Unsupported(f"無法解析：{s[i:i + 20]!r}")
        if m.lastgroup != "ws":
            out.append((m.lastgroup, m.group(m.lastgroup)))
        i = m.end()
    out.append(("end", ""))
    return out


class Parser:
    def __init__(self, wb, s, sheet):
        self.wb, self.t, self.i, self.sheet = wb, tokenize(s), 0, sheet

    def peek(self):
        return self.t[self.i]

    def take(self):
        self.i += 1
        return self.t[self.i - 1]

    def expect(self, v):
        k, x = self.take()
        if x != v:
            raise Unsupported(f"預期 {v!r}，得到 {x!r}")

    def parse(self):
        n = self.cmp()
        if self.peek()[0] != "end":
            raise Unsupported(f"多餘的內容：{self.peek()[1]!r}")
        return n

    def _bin(self, ops, sub):
        n = sub()
        while self.peek()[0] == "op" and self.peek()[1] in ops:
            op = self.take()[1]
            n = ("bin", op, n, sub())
        return n

    def cmp(self):
        return self._bin(("=", "<>", "<", "<=", ">", ">="), self.cat)

    def cat(self):
        return self._bin(("&",), self.add)

    def add(self):
        return self._bin(("+", "-"), self.mul)

    def mul(self):
        return self._bin(("*", "/"), self.pow)

    def pow(self):
        return self._bin(("^",), self.unary)

    def unary(self):
        k, v = self.peek()
        if k == "op" and v in ("-", "+"):
            self.take()
            n = self.unary()
            return ("neg", n) if v == "-" else ("pos", n)
        return self.post()

    def post(self):
        n = self.atom()
        while self.peek() == ("op", "%"):
            self.take()
            n = ("pct", n)
        return n

    def atom(self):
        k, v = self.take()
        if k == "num":
            return ("const", float(v))
        if k == "str":
            return ("const", v[1:-1].replace('""', '"'))
        if k == "ref":
            return self.ref(v)
        if k == "op" and v == "(":
            n = self.cmp()
            self.expect(")")
            return n
        if k == "op" and v == "{":
            rows, row = [], []
            while True:
                kk, vv = self.take()
                sign = 1
                if (kk, vv) == ("op", "-"):
                    sign = -1
                    kk, vv = self.take()
                if kk == "num":
                    row.append(sign * float(vv))
                elif kk == "str":
                    row.append(vv[1:-1].replace('""', '"'))
                elif kk == "name" and vv.upper() in ("TRUE", "FALSE"):
                    row.append(vv.upper() == "TRUE")
                else:
                    raise Unsupported("陣列常數內容")
                kk, vv = self.take()
                if vv == ",":
                    continue
                rows.append(row)
                row = []
                if vv == "}":
                    break
                if vv != ";":
                    raise Unsupported("陣列常數分隔")
            return ("const", rows)
        if k == "name":
            if self.peek() == ("op", "("):
                self.take()
                args = []
                if self.peek() != ("op", ")"):
                    while True:
                        if self.peek() in (("op", ","), ("op", ")")):
                            args.append(("const", None))
                        else:
                            args.append(self.cmp())
                        if self.peek() == ("op", ","):
                            self.take()
                            continue
                        break
                self.expect(")")
                return ("call", v.upper(), args)
            nm = self.wb.names_ci.get(v.lower())
            if nm is not None:
                if CELL.match(v):      # 名稱長得像儲存格位址：LibreOffice 把它當名稱，成品的值也是這樣算的；記下來供回報
                    self.wb.collisions.add((self.sheet, v, nm))
                return ("name", nm)
            m = CELL.match(v)
            if m:
                c, r = column_index_from_string(m.group(1).upper()), int(m.group(2))
                return ("ref", self.sheet, c, r, c, r)
            u = v.upper()
            if u in ("TRUE", "FALSE"):
                return ("const", u == "TRUE")
            # 沒有定義的名稱：與試算表相同，這一格是 #NAME?（不中止整本）。記下來，由呼叫端印出提醒，不默默略過。
            UNDEFINED_NAMES.add(v)
            return ("const", E_NAME)
        raise Unsupported(f"不預期的 {v!r}")

    def ref(self, v):
        sheet = self.sheet
        if "!" in v:
            if v.startswith("'"):      # 帶引號的工作表名可以含驚嘆號：找到收尾的引號（'' 是跳脫）再切
                j = 1
                while j < len(v):
                    if v[j] == "'":
                        if v[j + 1:j + 2] == "'":
                            j += 2; continue
                        break
                    j += 1
                if v[j + 1:j + 2] != "!":
                    raise Unsupported(f"看不懂的參照 {v!r}")
                sh, v = v[:j + 1], v[j + 2:]
            else:
                sh, v = v.split("!", 1)
            sheet = sh[1:-1].replace("''", "'") if sh.startswith("'") else sh
            if sheet not in self.wb.dims:
                raise Unsupported(f"找不到工作表 {sheet!r}")
            if "!" in v:      # Sheet!A1:Sheet!B2（兩端都帶工作表名；必須同一張）
                a_, rest = v.split(":", 1)
                sh2, b_ = rest.rsplit("!", 1)
                quoted = sh2.startswith("'")
                sh2 = sh2[1:-1].replace("''", "'") if quoted else sh2
                if sh2 != sheet:
                    raise Unsupported(f"跨工作表的範圍 {sheet}:{sh2}")
                if not quoted and re.fullmatch(r"[A-Za-z]{1,3}", sh2):
                    # 工作表名剛好也是合法的欄名（例如 PL）：LibreOffice 把「PL!F38:PL!J38」讀成 F38 到「PL 欄第 38 列」，
                    # 現行成品的值就是這樣算的。照它的讀法算（搬家不改值），並記下來供回報；這多半不是作者的原意。
                    self.wb.misreads.add((self.sheet, f"{sheet}!{a_}:{sh2}!{b_}"))
                    if os.environ.get("TEXTDB_AS_WRITTEN") != "1":      # 設為 1＝照公式字面算（用來量這個誤讀對結果的影響）
                        b_ = sh2 + re.sub(r"[^0-9]", "", b_)
                v = a_ + ":" + b_
        v = v.replace("$", "").upper()
        a, _, b = v.partition(":")
        b = b or a
        ma, mb = CELL.match(a), CELL.match(b)
        if ma and mb:
            c1, r1, c2, r2 = column_index_from_string(ma.group(1)), int(ma.group(2)), column_index_from_string(mb.group(1)), int(mb.group(2))
        else:   # 整欄
            c1, c2 = column_index_from_string(a), column_index_from_string(b)
            r1, r2 = 1, self.wb.dims[sheet][0]
        return ("ref", sheet, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))


# ---------------------------------------------------------------- 活頁簿
class Book:
    def __init__(self, path, cached=True):
        wf = openpyxl.load_workbook(path, data_only=False)
        wv = openpyxl.load_workbook(path, data_only=True) if cached else None      # cached=False：只要重算、不比對（recalc.py 用）
        self.cells = {}       # (sheet, col, row) -> 常數值 或 ("f", 公式文字)
        self.cached = {}      # (sheet, col, row) -> 快取值（只有公式格）
        self.dims = {}
        self.val = {}
        self.ast = {}
        self.busy = set()
        self.names = {}
        self.name_ast = {}
        for ws in wf.worksheets:
            vs = wv[ws.title] if wv is not None else None
            self.dims[ws.title] = (ws.max_row, ws.max_column)
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if v is None:
                        continue
                    key = (ws.title, c.column, c.row)
                    if c.data_type == "f":
                        f = v if isinstance(v, str) else getattr(v, "text", str(v))
                        self.cells[key] = ("f", f)
                        self.cached[key] = vs.cell(c.row, c.column).value if vs is not None else None
                    else:
                        self.cells[key] = self.norm(v)
        for nm, dn in wf.defined_names.items():
            self.names[nm] = dn.attr_text or ""
        self.names_ci = {}
        for nm in self.names:
            if nm.lower() in self.names_ci:      # 試算表的名稱不分大小寫；只差大小寫的兩個名稱無法分辨，直接報錯
                raise Unsupported(f"兩個名稱只差大小寫：{self.names_ci[nm.lower()]!r}、{nm!r}")
            self.names_ci[nm.lower()] = nm
        self.collisions = set()
        self.misreads = set()

    @staticmethod
    def norm(v):
        if isinstance(v, bool):
            return v
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, (datetime.datetime, datetime.date)):
            return serial(v)
        if isinstance(v, datetime.time):
            return (v.hour * 3600 + v.minute * 60 + v.second) / 86400.0
        return v

    def get(self, sheet, col, row):
        key = (sheet, col, row)
        if key in self.val:
            return self.val[key]
        c = self.cells.get(key)
        if c is None:
            return None
        if not (isinstance(c, tuple) and c[0] == "f"):
            self.val[key] = c
            return c
        if key in self.busy:
            raise Unsupported(f"循環參照：{sheet}!{get_column_letter(col)}{row}")
        self.busy.add(key)
        try:
            ast = Parser(self, c[1][1:], sheet).parse()
            v = self.ev(ast, key)
            v = scalar(v, key)
            if isinstance(v, int) and not isinstance(v, bool):
                v = float(v)
            if v is None:          # 公式的結果是空白格的參照 → 0
                v = 0.0
        finally:
            self.busy.discard(key)
        self.val[key] = v
        return v

    def name(self, nm, ctx):
        ast = self.name_ast.get(nm)
        if ast is None:
            ast = self.name_ast[nm] = Parser(self, self.names[nm].lstrip("="), ctx[0]).parse()
        return self.ev(ast, ctx)

    def ev(self, n, ctx):
        k = n[0]
        if k == "const":
            return n[1]
        if k == "ref":
            return Rng(self, n[1], n[2], n[3], n[4], n[5])
        if k == "name":
            return self.name(n[1], ctx)
        if k == "bin":
            a, b = self.ev(n[2], ctx), self.ev(n[3], ctx)
            if is_multi(a) or is_multi(b):
                return elementwise(n[1], a, b, ctx)
            return binop(n[1], scalar(a, ctx), scalar(b, ctx))
        if k in ("neg", "pos", "pct"):
            a = self.ev(n[1], ctx)
            f = (lambda x: binop("-", 0.0, x)) if k == "neg" else ((lambda x: binop("/", x, 100.0)) if k == "pct" else (lambda x: x))
            if is_multi(a):
                return [[f(v) for v in row] for row in arr2d(a)]
            return f(scalar(a, ctx))
        if k == "call":
            fn, args = n[1], n[2]
            if fn == "IF":
                c0 = self.ev(args[0], ctx)
                if is_multi(c0):      # 條件是陣列：逐格判斷（兩邊都先算好）
                    A = self.ev(args[1], ctx) if len(args) > 1 else True
                    B = self.ev(args[2], ctx) if len(args) > 2 else False

                    def pick(ctx_, c, x, y):
                        t_ = truth(c)
                        return t_ if isinstance(t_, Err) else (x if t_ else y)
                    return broadcast(pick, ctx, [c0, A, B])
                t = truth(scalar(c0, ctx))
                if isinstance(t, Err):
                    return t
                if t:
                    return self.ev(args[1], ctx) if len(args) > 1 else True
                return self.ev(args[2], ctx) if len(args) > 2 else False
            if fn == "IFERROR":
                v = self.ev(args[0], ctx)
                if not is_multi(v):
                    v = scalar(v, ctx)
                return self.ev(args[1], ctx) if isinstance(v, Err) else v
            if fn == "CHOOSE":
                i = num(scalar(self.ev(args[0], ctx), ctx))
                if isinstance(i, Err):
                    return i
                i = int(i)
                return self.ev(args[i], ctx) if 1 <= i < len(args) else E_VALUE
            f = FUNCS.get(fn)
            if f is None:
                raise Unsupported(f"不支援的函式 {fn}")
            vals = [self.ev(a, ctx) for a in args]
            if fn in SCALAR_FUNCS and any(is_multi(v) for v in vals):
                return broadcast(f, ctx, vals)
            return f(ctx, *vals)
        raise Unsupported(k)


def same(calc, cached):
    """與快取值比對：數值相對誤差 ≤ 1e-9；文字逐字相同；空字串結果的快取值是空的。"""
    if isinstance(cached, (datetime.datetime, datetime.date)):
        cached = serial(cached)
    if isinstance(cached, datetime.time):
        cached = (cached.hour * 3600 + cached.minute * 60 + cached.second) / 86400.0
    if cached is None:
        return calc is None or calc == ""
    if isinstance(cached, bool) or isinstance(calc, bool):
        if isinstance(cached, bool) and isinstance(calc, bool):
            return calc is cached
        return isinstance(calc, (int, float)) and isinstance(cached, (int, float)) and float(calc) == float(cached)
    if isinstance(cached, (int, float)):
        return isinstance(calc, (int, float)) and abs(calc - cached) <= 1e-9 * max(1.0, abs(calc), abs(cached))
    if isinstance(cached, str):
        if isinstance(calc, Err):
            return cached.startswith(calc.code) or cached.startswith("Err:")
        return calc == cached
    return False


def run(path, show=0):
    bk = Book(path)
    bad, unsup = [], {}
    n = 0
    for key in bk.cached:
        n += 1
        try:
            v = bk.get(*key)
        except Unsupported as e:
            unsup[str(e)] = unsup.get(str(e), 0) + 1
            bad.append((key, "不支援：" + str(e), bk.cached[key]))
            continue
        if not same(v, bk.cached[key]):
            bad.append((key, v, bk.cached[key]))
    return n, bad, unsup, bk


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--show", type=int, default=0)
    a = ap.parse_args()
    try:
        n, bad, unsup, bk = run(a.xlsx, a.show)
    except Exception as e:  # noqa: BLE001
        print(f"讀檔或計算失敗：{a.xlsx}：{type(e).__name__}: {e}", file=sys.stderr)
        return 2
    print(f"{a.xlsx}: 公式 {n}；一致 {n - len(bad)}；不一致 {len(bad)}" + (f"；不支援 {sum(unsup.values())}（{len(unsup)} 種）" if unsup else ""))
    for k, c in sorted(unsup.items(), key=lambda t: -t[1])[:10]:
        print(f"  不支援 ×{c}：{k}")
    for (sh, c, r), v, cv in bad[:a.show]:
        print(f"  {sh}!{get_column_letter(c)}{r}：程式 {v!r} ／快取 {cv!r} ／ {bk.cells[(sh, c, r)][1][:160]}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.setrecursionlimit(1000000)
    # 2026-12-17 Gemini S01-804-01：Windows 的 Python 可能拒絕 512 MB 堆疊（ValueError），依序退到 128、64 MB
    for _mb in (512, 128, 64):
        try:
            threading.stack_size(_mb * 1024 * 1024)
            break
        except (ValueError, RuntimeError):
            continue
    rc = []
    t = threading.Thread(target=lambda: rc.append(main()))
    t.start()
    t.join()
    sys.exit(rc[0] if rc else 2)
