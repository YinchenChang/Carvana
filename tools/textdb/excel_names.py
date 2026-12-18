"""具名範圍的 Excel 相容檢查與修正（Gemini G-T07、G-A01 第 06–10 批；2026-12-03）。

Microsoft Excel 不接受「長得像儲存格位址」的名稱：A1 位址（`vr26`、`nim10`、`pub27`：1–3 個字母＋數字，
欄 ≤ XFD、列 1–1,048,576）與 R1C1 寫法（`r32_A`、`c26_tel`：R 或 C 緊接數字）。LibreOffice 照存不誤，
Excel 開檔後這類名稱會被當成儲存格位址（重算歸零）或在修復時被刪、公式被改成固定值。

修法：名稱前加底線（`vr26` → `_vr26`），與 LibreOffice 26.2 存檔時的自動改名一致；公式中的引用同步改。
只改 xlsx 內的 XML（workbook.xml 的 definedName 與各工作表 <f> 的文字），快取值與其他內容一字不動，
所以改前改後逐格數值相同。

用法：
  python3 tools/model_governance/excel_names.py --check 檔案…      列出不相容名稱；有就結束碼 1
  python3 tools/model_governance/excel_names.py --fix 檔案…        就地修正
  python3 tools/model_governance/excel_names.py --check --all      掃本專案全部現行 dist（不含 software_ai/、physical_ai/）
"""
import argparse
import glob
import os
import re
import shutil
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
_A1 = re.compile(r"^([A-Za-z]{1,3})(\d+)$")
_RC = re.compile(r"^[RrCc]\d")
_DN = re.compile(r'(<definedName\b[^>]*\bname=")([^"]+)(")')
_F = re.compile(r"(<f\b[^>]*>)(.*?)(</f>)", re.S)


def _col(s):
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


def bad(name):
    """名稱是否與 Excel 的 A1 或 R1C1 位址衝突。"""
    m = _A1.match(name)
    if m and _col(m.group(1)) <= 16384 and 1 <= int(m.group(2)) <= 1048576:
        return "A1"
    if _RC.match(name):
        return "R1C1"
    return None


def _names(z):
    return [m.group(2) for m in _DN.finditer(z.read("xl/workbook.xml").decode("utf-8"))]


def check(path):
    with zipfile.ZipFile(path) as z:
        return [(n, bad(n)) for n in _names(z) if bad(n)]


def _sub_formula(text, mapping):
    """只換公式中字串常值以外的名稱權杖（大小寫不分）。"""
    pat = re.compile(r"(?<![A-Za-z0-9_.$!'])(" + "|".join(map(re.escape, mapping)) + r")(?![A-Za-z0-9_(!'])", re.I)
    low = {k.lower(): v for k, v in mapping.items()}
    parts = text.split("&quot;") if "&quot;" in text else text.split('"')
    sep = "&quot;" if "&quot;" in text else '"'
    for i in range(0, len(parts), 2):      # 偶數段在引號外
        parts[i] = pat.sub(lambda m: low[m.group(1).lower()], parts[i])
    return sep.join(parts)


def fix(path):
    """就地修正；回傳 {舊名: 新名}。"""
    with zipfile.ZipFile(path) as z:
        names = _names(z)
        mapping = {n: "_" + n for n in names if bad(n)}
        if not mapping:
            return {}
        taken = {n.lower() for n in names}
        for old, new in mapping.items():
            if new.lower() in taken:
                raise RuntimeError(f"{path}：改名後的 {new} 已存在，需人工處理")
        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(os.path.abspath(path)))
        os.close(fd)
        with zipfile.ZipFile(tmp, "w") as out:
            for info in z.infolist():
                data = z.read(info.filename)
                if info.filename == "xl/workbook.xml" or (info.filename.startswith("xl/worksheets/") and info.filename.endswith(".xml")):
                    s = data.decode("utf-8")
                    if info.filename == "xl/workbook.xml":
                        s = _DN.sub(lambda m: m.group(1) + mapping.get(m.group(2), m.group(2)) + m.group(3), s)
                        # definedName 本身的參照文字也可能引用其他名稱
                        s = re.sub(r"(<definedName\b[^>]*>)(.*?)(</definedName>)",
                                   lambda m: m.group(1) + _sub_formula(m.group(2), mapping) + m.group(3), s, flags=re.S)
                    else:
                        s = _F.sub(lambda m: m.group(1) + _sub_formula(m.group(2), mapping) + m.group(3), s)
                    data = s.encode("utf-8")
                out.writestr(info, data)
    shutil.move(tmp, path)
    return mapping


def all_dist():
    fs = []
    for f in sorted(glob.glob(os.path.join(ROOT, "*", "dist", "*.xlsx")) + glob.glob(os.path.join(ROOT, "markets", "*", "dist", "*.xlsx"))
                    + glob.glob(os.path.join(ROOT, "*", "model", "*.xlsx"))):
        rel = os.path.relpath(f, ROOT)
        if rel.startswith(("software_ai", "physical_ai")) or "_待刪除" in rel:
            continue
        fs.append(f)
    return fs


def main():
    ap = argparse.ArgumentParser()
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--check", action="store_true")
    g.add_argument("--fix", action="store_true")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("files", nargs="*")
    a = ap.parse_args()
    files = all_dist() if a.all else a.files
    n_bad = 0
    for f in files:
        if a.check:
            b = check(f)
            if b:
                n_bad += 1
                print(f"{os.path.relpath(f, ROOT)}：" + "、".join(f"{n}（{k}）" for n, k in b))
        else:
            m = fix(f)
            if m:
                print(f"{os.path.relpath(f, ROOT)}：" + "、".join(f"{k}→{v}" for k, v in m.items()))
    if a.check:
        print(f"掃描 {len(files)} 檔，不相容 {n_bad} 檔")
        sys.exit(1 if n_bad else 0)


if __name__ == "__main__":
    main()
