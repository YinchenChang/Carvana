#!/usr/bin/env python3
"""用程式重算活頁簿並把結果寫回檔案（取代建置流程裡「LibreOffice 重算存檔」那一步）。

用法：python3 tools/textdb/recalc.py <輸入.xlsx> <輸出.xlsx>
  輸入：建置程式（openpyxl）寫出的活頁簿，公式格沒有值。
  輸出：同一本活頁簿，每個公式格補上 tools/textdb/engine.py 算出的值；公式文字、具名範圍原樣不動；格式只有一種改動：DATE()、DATEVALUE() 的結果在格式是「通用」時套日期格式（與試算表相同）。
  之後任何程式用 openpyxl（data_only=True）讀到的值，就是程式算的值。
結束碼：0＝成功；1＝有不支援的寫法（不寫出檔案）；2＝讀寫錯誤。
本程式不含任何模型參數。
"""
import os
import re
import sys
import threading
import zipfile
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import engine  # noqa: E402
from openpyxl.utils import column_index_from_string  # noqa: E402

CELL_RE = re.compile(rb'<c\b([^>]*?)(/>|>(.*?)</c>)', re.S)
R_RE = re.compile(rb'\br="([A-Z]+)(\d+)"')
T_RE = re.compile(rb'\s+t="[^"]*"')
V_RE = re.compile(rb'<v\s*/>|<v>.*?</v>', re.S)
BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")


def sheet_paths(z):
    """工作表名稱 → zip 內的 XML 路徑。"""
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rid = {}
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = m.group(0)
        i, t = re.search(r'Id="([^"]+)"', tag), re.search(r'Target="([^"]+)"', tag)
        if i and t:
            tgt = t.group(1)
            rid[i.group(1)] = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
    out = {}
    for m in re.finditer(r"<sheet\b[^>]*>", wbx):
        tag = m.group(0)
        n = re.search(r'name="([^"]*)"', tag).group(1)
        r = re.search(r'r:id="([^"]+)"', tag).group(1)
        n = n.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'")
        out[n] = rid[r]
    return out


def enc(v):
    """值 → (t 屬性, <v> 內容)。"""
    if isinstance(v, bool):
        return b"b", b"1" if v else b"0"
    if isinstance(v, float) and (v != v or v in (float("inf"), float("-inf"))):
        return b"e", b"#NUM!"      # 無限大或非數字不是合法的 xlsx 數值；與試算表相同，寫成 #NUM!
    if isinstance(v, (int, float)):
        # 與 LibreOffice 存檔相同：寫 15 位有效數字。這樣由成品再產生的 json、HTML 才不會只因為第 16、17 位而每次都不同
        x = float(format(float(v), ".15g"))
        t = repr(x)
        return None, (t[:-2] if t.endswith(".0") else t).encode()
    if isinstance(v, engine.Err):
        return b"e", escape(v.code).encode("utf-8")
    s = "" if v is None else str(v)
    return b"str", escape(BAD_XML.sub("", s)).encode("utf-8")


S_RE = re.compile(rb'\bs="(\d+)"')


class Styles:
    """styles.xml 的 cellXfs：查某個樣式是不是「通用格式」，需要時加一個只把數字格式改成日期的樣式。"""

    def __init__(self, xml):
        self.xml = xml
        m = re.search(rb'<cellXfs\b[^>]*>(.*?)</cellXfs>', xml, re.S)
        self.xfs = re.findall(rb'<xf\b[^>]*?(?:/>|>.*?</xf>)', m.group(1), re.S) if m else []
        self.added = {}

    def general(self, i):
        if i >= len(self.xfs):
            return False
        m = re.search(rb'numFmtId="(\d+)"', self.xfs[i])
        return m is None or m.group(1) == b"0"

    def date_style(self, i):
        if i not in self.added:
            xf = self.xfs[i] if i < len(self.xfs) else b'<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
            xf = re.sub(rb'\s+applyNumberFormat="[^"]*"', b"", xf)
            if b"numFmtId=" in xf:
                xf = re.sub(rb'numFmtId="\d+"', b'numFmtId="14" applyNumberFormat="1"', xf, count=1)
            else:
                xf = xf.replace(b"<xf", b'<xf numFmtId="14" applyNumberFormat="1"', 1)
            self.added[i] = len(self.xfs) + len(self.added), xf
        return self.added[i][0]

    def output(self):
        if not self.added:
            return self.xml
        new = b"".join(xf for _, xf in sorted(self.added.values()))
        n = len(self.xfs) + len(self.added)

        def fix(m):
            head = re.sub(rb'count="\d+"', b'count="' + str(n).encode() + b'"', m.group(1))
            return head + m.group(2) + new + b"</cellXfs>"
        return re.sub(rb'(<cellXfs\b[^>]*>)(.*?)</cellXfs>', fix, self.xml, count=1, flags=re.S)


def rewrite(xml, title, bk, styles):
    def fix(m):
        attrs, body = m.group(1), m.group(3)
        if body is None or b"<f" not in body:
            return m.group(0)
        r = R_RE.search(attrs)
        key = (title, column_index_from_string(r.group(1).decode()), int(r.group(2)))
        val = bk.get(*key)
        t, v = enc(val)
        if isinstance(val, engine.DateNum) and styles is not None:      # 日期結果而格式是通用：套日期格式（與試算表相同）
            sm = S_RE.search(attrs)
            si = int(sm.group(1)) if sm else 0
            if styles.general(si):
                ns = b's="' + str(styles.date_style(si)).encode() + b'"'
                attrs = S_RE.sub(ns, attrs) if sm else attrs + b" " + ns
        attrs = T_RE.sub(b"", attrs)
        if t:
            attrs += b' t="' + t + b'"'
        body = V_RE.sub(b"", body) + b"<v>" + v + b"</v>"
        return b"<c" + attrs + b">" + body + b"</c>"
    return CELL_RE.sub(fix, xml)


def main(src, dst):
    engine.UNDEFINED_NAMES.clear()
    bk = engine.Book(src, cached=False)
    unsup = {}
    for key in bk.cached:
        try:
            bk.get(*key)
        except engine.Unsupported as e:
            unsup[str(e)] = unsup.get(str(e), 0) + 1
    if unsup:
        for k, c in sorted(unsup.items(), key=lambda t: -t[1])[:10]:
            print(f"不支援 ×{c}：{k}", file=sys.stderr)
        return 1
    tmp = dst + ".tmp"
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        paths = {p: t for t, p in sheet_paths(zi).items()}
        styles = Styles(zi.read("xl/styles.xml")) if "xl/styles.xml" in zi.namelist() else None
        held = None
        for info in zi.infolist():
            if info.filename == "xl/styles.xml":
                held = info
                continue
            data = zi.read(info.filename)
            if info.filename in paths:
                data = rewrite(data, paths[info.filename], bk, styles)
            zo.writestr(info, data)
        if held is not None:
            zo.writestr(held, styles.output())
    os.replace(tmp, dst)
    print(f"{dst}：公式 {len(bk.cached)} 格已由程式計算並寫回")
    if engine.UNDEFINED_NAMES:      # 與試算表相同算成 #NAME?，但要讓人看得到
        print(f"提醒：{dst} 的公式用到沒有定義的名稱（該格算成 #NAME?）：{sorted(engine.UNDEFINED_NAMES)}", file=sys.stderr)
    if bk.misreads:
        ex = "、".join(f"{sh} 頁的 {t}" for sh, t in sorted(bk.misreads)[:5])
        print(f"警告：{len(bk.misreads)} 種範圍寫法被 LibreOffice 誤讀（工作表名同時是欄名），本程式照現行成品的讀法算；請另開改值 PR 修正公式：{ex}")
    if bk.collisions:
        ex = "、".join(f"{sh} 頁的 {tok}（名稱 {nm}）" for sh, tok, nm in sorted(bk.collisions)[:5])
        print(f"提醒：{len(bk.collisions)} 處公式裡的字樣同時是儲存格位址也是具名範圍，照 LibreOffice 的讀法當成名稱：{ex}")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    sys.setrecursionlimit(1000000)
    # 2026-12-17 Gemini S01-804-01：Windows 的 Python 可能拒絕 512 MB 堆疊（ValueError），依序退到 128、64 MB
    for _mb in (512, 128, 64):
        try:
            threading.stack_size(_mb * 1024 * 1024)
            break
        except (ValueError, RuntimeError):
            continue
    rc = []
    t = threading.Thread(target=lambda: rc.append(main(sys.argv[1], sys.argv[2])))
    t.start()
    t.join()
    sys.exit(rc[0] if rc else 2)
