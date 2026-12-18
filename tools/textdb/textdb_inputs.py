#!/usr/bin/env python3
"""個股與市場模型的輸入表（CSV）：讓建置程式裡寫死的輸入值改由 `<模型資料夾>/data/inputs/in.csv` 擁有
（規則檔《範圍_AI供應鏈》第 28 條：資料以 CSV 儲存）。

建置程式的用法（在寫 In 頁的迴圈之前加一行）：
    rows = textdb_inputs.own(rows, __file__)
`rows` 是建置程式原本的輸入列清單，每列 (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源[, 第二來源, …])；("sec", 標題) 是分節列。

哪些列由 CSV 擁有：只有「低、基準、高三個值在程式裡都是寫死的常數」的列。
值是從上游模型讀來的、或由其他變數算出來的列，不進 CSV、照舊由程式產生（否則上游一改，這裡會停在舊值）。
判定方式：匯出時用語法樹讀建置程式原始碼找出寫死的列，再確認執行時該列的值與原始碼的常數相同。

CSV 欄位（前九欄依文字資料庫規格 v0.1 的輸入表）：
  name, value, unit, tag, low, high, source, date, note_zh, source2, program_fields
  value＝基準；note_zh＝項目名稱；date 留空（程式裡沒有這項資料）。
  program_fields：這一列裡仍由程式產生、CSV 不擁有的欄位（例如來源說明裡嵌了上游檔名時的 source），以分號分隔；空白＝全部由 CSV 擁有。
    也可以是 low／value／high（以及原本就有的 tag）：建置程式在套用輸入表之後又改寫這一格（例：連到 PL 頁的公式、版本後段改的算式）。
    這些欄位不套用輸入表；輸入表裡的值是成品內容的副本，給人讀，由 tools/textdb/check_inputs_vs_dist.py 檢查與成品一致
    （2026-12-14，Gemini S01-818-01、A02-tsmc-01、A02-mediatek-01）。要讓輸入表真正擁有這一格，要先刪掉建置程式裡的改寫，
    再把該欄位從 program_fields 拿掉。
值的型別：數值照 Python repr 寫出；開頭是 = 的是寫成算式的輸入；其餘是文字；空白＝沒有值。

注意：每週換價的價格輸入在 CSV 裡是錨點值；最新收盤由 tools/weekly_px/hook.py 在建置最後換上（與改造前相同）。

命令列：
  TEXTDB_INPUTS_EXPORT=1 python3 <建置程式> …      執行一次建置並把 CSV 匯出（搬家時用一次）
  python3 tools/textdb/textdb_inputs.py literals <建置程式>   列出語法樹找到的寫死列（除錯用）
"""
import ast
import csv
import os
import sys

COLS = ["name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh", "source2", "program_fields"]
I_KEY, I_ITEM, I_UNIT, I_LO, I_BASE, I_HI, I_TAG, I_SRC, I_SRC2 = range(9)
FIELD_OF = {I_TAG: "tag", I_SRC: "source", I_SRC2: "source2"}
_NO = object()


def csv_path(builder_file):
    return os.path.join(os.path.dirname(os.path.abspath(builder_file)), "data", "inputs", "in.csv")


# ------------------------------------------------------------ 語法樹：找寫死的列
def _const(node):
    """只由常數構成的運算式 → 值；否則 _NO。"""
    for n in ast.walk(node):
        if isinstance(n, (ast.Name, ast.Call, ast.Attribute, ast.Subscript, ast.JoinedStr, ast.Lambda, ast.IfExp,
                          ast.ListComp, ast.DictComp, ast.GeneratorExp, ast.Starred)):
            return _NO
    try:
        return eval(compile(ast.Expression(node), "<const>", "eval"), {"__builtins__": {}}, {})
    except Exception:  # noqa: BLE001
        return _NO


def literal_rows(builder_file):
    """{鍵: [ {欄位索引: 常數值}, … ]}：原始碼中第一個元素是字串常數、至少 8 個元素的 tuple 或呼叫的位置參數。"""
    tree = ast.parse(open(builder_file, encoding="utf-8").read())
    out = {}
    for n in ast.walk(tree):
        elts = n.elts if isinstance(n, ast.Tuple) else (n.args if isinstance(n, ast.Call) else None)
        if not elts or len(elts) < 8:
            continue
        k = _const(elts[0])
        if not isinstance(k, str) or k == "sec":
            continue
        vals = {i: _const(e) for i, e in enumerate(elts[:9]) if i >= I_ITEM}
        if any(vals.get(i, _NO) is _NO for i in (I_LO, I_BASE, I_HI)):
            continue
        out.setdefault(k, []).append({i: v for i, v in vals.items() if v is not _NO})
    return out


_LIT_CACHE = {}


def _runtime_changed(builder_file, key, i, value):
    """建置程式交進來的值，是否與它原始碼裡寫的常數不同（＝執行時被改過，例如敏感度覆寫在套用輸入表之前就生效）。
    是的話這個值要保留，不能被輸入表蓋掉：否則敏感度的低／高案例會全部變回基準。
    限制：這類建置程式的 @lo／@hi 覆寫取的是原始碼裡的低／高值；改了輸入表的低／高欄而沒改原始碼時，覆寫案例不會跟著變。"""
    if builder_file not in _LIT_CACHE:
        _LIT_CACHE[builder_file] = literal_rows(builder_file)
    cands = [c for c in (_LIT_CACHE[builder_file].get(key) or []) if i in c]
    if not cands:      # 原始碼裡找不到這一欄的常數：無從判斷，照舊由輸入表擁有
        return False
    return not any(_same(c[i], value) for c in cands)


# ------------------------------------------------------------ CSV 讀寫
def _enc(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        raise ValueError(f"輸入不得為布林值：{v!r}")
    if isinstance(v, (int, float)):
        return repr(v)
    if not isinstance(v, str):      # 字典、清單等（例：逐年表）不是單一輸入值，不進輸入表
        raise ValueError(f"輸入不是單一數值或文字：{type(v).__name__}")
    s = v
    if _dec(s) != s:
        raise ValueError(f"文字輸入會被讀成數值或空白，無法無損存成 CSV：{s!r}")
    return s


def _dec(s):
    if s == "":
        return None
    try:
        return int(s)
    except ValueError:
        pass
    try:
        return float(s)
    except ValueError:
        return s


def _same(a, b):
    if isinstance(a, bool) or isinstance(b, bool):
        return a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return a == b and isinstance(a, int) == isinstance(b, int)
    return type(a) is type(b) and a == b


def load(path):
    out = {}
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.DictReader(fh)
        if rd.fieldnames != COLS:
            sys.exit(f"{path}：欄位應為 {COLS}，實際 {rd.fieldnames}")
        for row in rd:
            if row["name"] in out:
                sys.exit(f"{path}:{rd.line_num}：鍵重複 {row['name']}")
            out[row["name"]] = row
    return out


def export(rows, builder_file, has_src2=True, lit=None):
    lit = (_LIT_CACHE.get(builder_file) or literal_rows(builder_file)) if lit is None else lit
    path = csv_path(builder_file)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    n = skipped = 0
    seen = set()
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(COLS)
        for r in rows:
            if not r or r[0] == "sec" or len(r) < 8 or not isinstance(r[0], str):
                continue
            k = r[0]
            cands = [c for c in lit.get(k, []) if all(_same(c[i], r[i]) for i in (I_LO, I_BASE, I_HI))]
            if not cands or k in seen:
                skipped += 1
                continue
            try:
                vals = [_enc(r[I_BASE]), _enc(r[I_LO]), _enc(r[I_HI])]
            except ValueError:
                skipped += 1
                continue
            seen.add(k)
            c = cands[0]
            prog = [name for i, name in FIELD_OF.items() if i < len(r) and (has_src2 or i != I_SRC2) and not (i in c and _same(c[i], r[i]))]
            get = lambda i: ("" if i >= len(r) or r[i] is None else str(r[i]))  # noqa: E731
            w.writerow([k, vals[0], get(I_UNIT), get(I_TAG), vals[1], vals[2], get(I_SRC), "", get(I_ITEM), get(I_SRC2) if has_src2 else "", ";".join(prog)])
            n += 1
    print(f"輸入表已匯出：{os.path.relpath(path)}（CSV 擁有 {n} 列；由程式產生、不進 CSV {skipped} 列）")
    return rows


def own(rows, builder_file, has_src2=True, variant=False, lit=None):
    """回傳把 CSV 擁有的欄位換成 CSV 值之後的 rows。has_src2=False：第 9 個元素不是第二來源（例如是備註），CSV 不接管。"""
    if variant:
        # 建置程式正在跑「不是現行版」的變體（例：版本沿革逐項拆解，只開部分改動）。這時輸入列本來就和現行版不同，
        # 輸入表（只記現行版）不能蓋過去，也不檢查鍵是否齊全：原樣回傳。
        return rows
    if os.environ.get("TEXTDB_INPUTS_EXPORT") == "1":
        return export(rows, builder_file, has_src2, lit)
    if lit is not None:
        _LIT_CACHE[builder_file] = lit
    path = csv_path(builder_file)
    if not os.path.exists(path):
        sys.exit(f"找不到輸入表 {path}（輸入由 CSV 擁有；要重新匯出請設 TEXTDB_INPUTS_EXPORT=1 跑一次建置）")
    table = load(path)
    out, used, kept = [], set(), []
    for r in rows:
        k = r[0] if r else None
        row = table.get(k) if isinstance(k, str) and k != "sec" and len(r) >= 8 else None
        if row is None:
            out.append(r)
            continue
        used.add(k)
        prog = set(filter(None, row["program_fields"].split(";")))
        new = list(r)
        for i, col in ((I_LO, "low"), (I_BASE, "value"), (I_HI, "high")):
            if col in prog:
                continue            # 由程式產生（建置程式之後會改寫這一格）：輸入表只是副本，不套用
            if _runtime_changed(builder_file, k, i, r[i]):
                kept.append(k)      # 執行時覆寫過的值：保留
            else:
                new[i] = _dec(row[col])
        for i, name in FIELD_OF.items():
            if i < len(new) and name not in prog and (has_src2 or i != I_SRC2):
                new[i] = row[name] if row[name] != "" else (None if r[i] is None else "")
        out.append(tuple(new) if isinstance(r, tuple) else new)
    diff = [r[0] for r, n in zip(rows, out) if r is not n and any(not _same(r[i], n[i]) for i in (I_LO, I_BASE, I_HI))]
    if diff:      # 有人改了建置程式裡的值但沒改輸入表（或反過來）：以輸入表為準，並明講
        print(f"提醒：{len(diff)} 個輸入在建置程式裡的值與輸入表不同，以輸入表為準：{', '.join(diff[:10])}{'…' if len(diff) > 10 else ''}")
    if kept:
        print(f"提醒：{len(set(kept))} 個輸入在執行時被覆寫（例如敏感度案例），保留覆寫值、不套輸入表：{', '.join(sorted(set(kept))[:10])}")
    extra = sorted(set(table) - used)
    if extra:
        sys.exit(f"{path}：輸入表有 {len(extra)} 個鍵在建置程式裡找不到（{', '.join(extra[:8])}）；請刪掉或改回正確的鍵")
    return out


def own_wide(rows, builder_file, groups=((3, 4, 5), (6, 7, 8)), tag=9, src=10, suffixes=("", "@2")):
    """一列有兩組以上「低、基準、高」的建置程式（例：markets/chip_bridge 的 GB300／VR200 兩代）。
    每組拆成一列交給輸入表，鍵加後綴（第一組不加）；回來後再組回原本的列。
    輸入表擁有每組的低／基準／高；標記與來源只由第一組的列擁有（其他組的列 program_fields 註明）。項目與單位同 own()，不由輸入表擁有。"""
    def split(r, extra=()):
        return [(r[0] + sfx, r[1], r[2], r[g[0]], r[g[1]], r[g[2]], r[tag], r[src]) for g, sfx in zip(groups, suffixes)]
    lit = {}
    for k, cands in literal_rows_wide(builder_file, len(groups) * 3 + 5).items():
        for c in cands:
            for gi, (g, sfx) in enumerate(zip(groups, suffixes)):
                d = {I_ITEM: c.get(1, _NO), I_UNIT: c.get(2, _NO), I_LO: c.get(g[0], _NO), I_BASE: c.get(g[1], _NO), I_HI: c.get(g[2], _NO)}
                if gi == 0:      # 標記與來源一列只有一份，由第一組的列擁有；其他組的列記為由程式產生（program_fields），改了不生效
                    d.update({I_TAG: c.get(tag, _NO), I_SRC: c.get(src, _NO)})
                lit.setdefault(k + sfx, []).append(d)
    for k in lit:
        lit[k] = [{i: v for i, v in c.items() if v is not _NO} for c in lit[k]]
        lit[k] = [c for c in lit[k] if all(i in c for i in (I_LO, I_BASE, I_HI))]
    flat = []
    for r in rows:
        flat.extend([r] if (not r or r[0] == "sec" or len(r) <= src) else split(r))
    got = own(flat, builder_file, has_src2=False, lit=lit)
    out, i = [], 0
    for r in rows:
        if not r or r[0] == "sec" or len(r) <= src:
            out.append(got[i]); i += 1; continue
        parts = got[i:i + len(groups)]; i += len(groups)
        new = list(r)
        for g, p in zip(groups, parts):
            new[g[0]], new[g[1]], new[g[2]] = p[I_LO], p[I_BASE], p[I_HI]
        new[tag], new[src] = parts[0][I_TAG], parts[0][I_SRC]
        out.append(tuple(new) if isinstance(r, tuple) else new)
    return out


def literal_rows_wide(builder_file, n):
    """{鍵: [ {位置: 常數值} ]}：原始碼中第一個元素是字串常數、恰好 n 個元素的 tuple。"""
    tree = ast.parse(open(builder_file, encoding="utf-8").read())
    out = {}
    for node in ast.walk(tree):
        if isinstance(node, ast.Tuple) and len(node.elts) == n:
            k = _const(node.elts[0])
            if isinstance(k, str) and k != "sec":
                out.setdefault(k, []).append({i: _const(e) for i, e in enumerate(node.elts) if i >= 1})
    return out


def literal_rows_mapped(builder_file, pos):
    """原始碼中第一個元素是字串常數的 tuple 或呼叫參數，依 pos（{標準欄位索引: 原始位置}）轉成標準欄位。"""
    tree = ast.parse(open(builder_file, encoding="utf-8").read())
    need = max(pos.values()) + 1
    out = {}
    for n in ast.walk(tree):
        elts = n.elts if isinstance(n, ast.Tuple) else (n.args if isinstance(n, ast.Call) else None)
        if not elts or len(elts) < need:
            continue
        k = _const(elts[0])
        if not isinstance(k, str) or k.lower() == "sec":
            continue
        d = {i: _const(elts[p]) for i, p in pos.items() if i != I_KEY}
        if any(d.get(i, _NO) is _NO for i in (I_LO, I_BASE, I_HI)):
            continue
        out.setdefault(k, []).append({i: v for i, v in d.items() if v is not _NO})
    return out


def _to_std(r, pos):
    return tuple(r[pos[i]] if i in pos else None for i in range(I_SRC + 1))


def _from_std(r, std, pos):
    new = list(r)
    for i, p in pos.items():
        if i in (I_LO, I_BASE, I_HI, I_TAG, I_SRC):
            new[p] = std[i]
    return tuple(new) if isinstance(r, tuple) else new


def own_mapped(rows, builder_file, pos, variant=False):
    """欄位順序與標準不同的輸入清單（pos＝{標準欄位索引: 原始位置}，例 {I_KEY:0, I_ITEM:1, I_UNIT:2, I_LO:3, I_BASE:4, I_HI:5, I_TAG:6, I_SRC:8}）。
    轉成標準順序交給輸入表，再把低／基準／高、標記、來源寫回原位置；其他欄位不動。"""
    need = max(pos.values()) + 1
    ok = lambda r: bool(r) and len(r) >= need and isinstance(r[0], str) and r[0].lower() != "sec"  # noqa: E731
    std = [(_to_std(r, pos) if ok(r) else r) for r in rows]
    got = own(std, builder_file, has_src2=False, variant=variant, lit=literal_rows_mapped(builder_file, pos))
    return [(_from_std(r, g, pos) if ok(r) else g) for r, g in zip(rows, got)]


def own_row_mapped(row, builder_file, pos):
    """own_mapped 的逐列版（建置程式以 inp(...) 一列一列加）。"""
    if builder_file not in _LIT_CACHE:
        _LIT_CACHE[builder_file] = literal_rows_mapped(builder_file, pos)
    std = own_row(_to_std(row, pos), builder_file, has_src2=False)
    return _from_std(row, std, pos)


# ------------------------------------------------------------ 逐列用法（建置程式用 inp(...) 一列一列加的寫法）
_STATE = {}      # 建置程式路徑 -> dict(table, used, rows)


def own_row(row, builder_file, has_src2=True):
    """inp() 內呼叫：回傳把 CSV 擁有的欄位換成 CSV 值之後的這一列。匯出模式下原樣回傳，建置結束時把 CSV 寫出。
    建置結束時檢查輸入表裡沒被用到的鍵。
    has_src2=False：這個建置程式的第 9 個元素不是「第二來源」（例如是備註或旗標），CSV 不接管它。"""
    import atexit
    st = _STATE.get(builder_file)
    if st is None:
        exporting = os.environ.get("TEXTDB_INPUTS_EXPORT") == "1"
        path = csv_path(builder_file)
        if not exporting and not os.path.exists(path):
            sys.exit(f"找不到輸入表 {path}（輸入由 CSV 擁有；要重新匯出請設 TEXTDB_INPUTS_EXPORT=1 跑一次建置）")
        st = _STATE[builder_file] = dict(exporting=exporting, table={} if exporting else load(path), used=set(), rows=[], diff=[], kept=set())

        def finish():
            if st["exporting"]:
                export(st["rows"], builder_file, has_src2)
                return
            if st["diff"]:
                print(f"提醒：{len(st['diff'])} 個輸入在建置程式裡的值與輸入表不同，以輸入表為準：{', '.join(st['diff'][:10])}")
            if st["kept"]:
                print(f"提醒：{len(st['kept'])} 個輸入在執行時被覆寫（例如敏感度案例），保留覆寫值、不套輸入表：{', '.join(sorted(st['kept'])[:10])}")
            extra = sorted(set(st["table"]) - st["used"])
            if extra:
                print(f"警告：{csv_path(builder_file)} 有 {len(extra)} 個鍵這次建置沒用到（{', '.join(extra[:8])}）", file=sys.stderr)
        atexit.register(finish)
    if st["exporting"]:
        st["rows"].append(tuple(row))
        return row
    k = row[0] if row else None
    r = st["table"].get(k) if isinstance(k, str) and len(row) >= 8 else None
    if r is None:
        return row
    st["used"].add(k)
    prog = set(filter(None, r["program_fields"].split(";")))
    new = list(row)
    for i, col in ((I_LO, "low"), (I_BASE, "value"), (I_HI, "high")):
        if col in prog:      # 由程式產生：輸入表只是副本，不套用（見 own()）
            continue
        if _runtime_changed(builder_file, k, i, row[i]):      # 執行時覆寫過的值保留（見 _runtime_changed）
            st["kept"].add(k)
        else:
            new[i] = _dec(r[col])
    for i, name in FIELD_OF.items():
        if i < len(new) and name not in prog and (has_src2 or i != I_SRC2):
            new[i] = r[name] if r[name] != "" else (None if row[i] is None else "")
    if any(not _same(row[i], new[i]) for i in (I_LO, I_BASE, I_HI)):
        st["diff"].append(k)
    return tuple(new) if isinstance(row, tuple) else new


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "literals":
        d = literal_rows(sys.argv[2])
        print(f"{sys.argv[2]}：寫死的列 {len(d)} 個鍵")
        for k, v in list(d.items())[:20]:
            print("  ", k, v[0].get(I_LO), v[0].get(I_BASE), v[0].get(I_HI), "" if len(v) == 1 else f"（{len(v)} 處）")
    else:
        sys.exit(__doc__)
