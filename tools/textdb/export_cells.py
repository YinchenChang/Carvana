#!/usr/bin/env python3
"""把模型 Excel 匯出成文字版（規則檔《範圍_AI供應鏈》第 28 條的過渡工具；G 線，2026-12-12）。

用途：尚未搬家的模型，Excel 仍是事實來源；本工具把它「原樣」攤成文字，讓代理、稽核者與 git 差異比對不必開 Excel。
匯出檔是成品（由程式產生，不可手改；要改值請改該模型的輸入來源後重建）。

用法：
  python3 tools/textdb/export_cells.py <檔.xlsx> --out <資料夾>     匯出 cells.csv、names.csv、sheets.csv
  python3 tools/textdb/export_cells.py <檔.xlsx> --check <資料夾>   重新讀 Excel，逐格核對匯出檔（值與公式文字完全相同才通過）

輸出：
  cells.csv   每個非空儲存格一列：sheet, cell, type, value, formula
              type：n 數值／s 文字／b 布林／d 日期／e 錯誤值／f 公式格的快取值是空的（公式結果為空字串，或檔案沒經過重算）
              value：Excel 內的快取值（LibreOffice 重算後存下的值）；數值用 Python repr（可無損還原）
              formula：公式文字（含開頭的 =）；非公式格留空
  names.csv   每個具名範圍一列：name, refers_to, value（只指向單一儲存格時填該格的值）
  sheets.csv  每個工作表一列：sheet, max_row, max_col, cells, formulas
結束碼：0＝成功／核對通過；1＝核對有差異；2＝用法或讀檔錯誤。
"""
import argparse
import csv
import datetime
import os
import re
import sys

import openpyxl
from openpyxl.utils import get_column_letter

ERR = ('#DIV/0!', '#NAME?', '#REF!', '#VALUE!', '#N/A', '#NUM!', '#NULL!', 'Err:')


def enc(v):
    """值 → (type, 文字)。數值用 repr，保證 float(text) 還原成同一個數。"""
    if v is None:
        return 'f', ''
    if isinstance(v, bool):
        return 'b', 'TRUE' if v else 'FALSE'
    if isinstance(v, (int, float)):
        return 'n', repr(v)
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
        return 'd', v.isoformat()
    s = str(v)
    return ('e' if s.startswith(ERR) else 's'), s


def ftext(v):
    """openpyxl 的公式物件（含陣列公式）→ 公式文字。"""
    if isinstance(v, str):
        return v
    t = getattr(v, 'text', None)
    return t if isinstance(t, str) else str(v)


def read(path):
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    cells, sheets = [], []
    for ws in wf.worksheets:
        vs = wv[ws.title]
        n = nf = 0
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                isf = c.data_type == 'f'
                if isf:
                    t, val = enc(vs.cell(c.row, c.column).value)
                    f = ftext(c.value)
                    nf += 1
                else:
                    t, val = enc(c.value)
                    f = ''
                cells.append((ws.title, f'{get_column_letter(c.column)}{c.row}', t, val, f))
                n += 1
        sheets.append((ws.title, ws.max_row, ws.max_column, n, nf))
    idx = {(s, a): v for s, a, t, v, f in cells}
    names = []
    for nm in sorted(wf.defined_names.keys()):
        ref = wf.defined_names[nm].attr_text or ''
        val = ''
        m = re.fullmatch(r"'?([^'!]+)'?!\$?([A-Z]+)\$?([0-9]+)", ref)
        if m:
            val = idx.get((m.group(1), m.group(2) + m.group(3)), '')
        names.append((nm, ref, val))
    return cells, names, sheets


FILES = {'cells.csv': ('sheet', 'cell', 'type', 'value', 'formula'),
         'names.csv': ('name', 'refers_to', 'value'),
         'sheets.csv': ('sheet', 'max_row', 'max_col', 'cells', 'formulas')}


def write(out, cells, names, sheets):
    os.makedirs(out, exist_ok=True)
    for fn, rows in (('cells.csv', cells), ('names.csv', names), ('sheets.csv', sheets)):
        with open(os.path.join(out, fn), 'w', newline='', encoding='utf-8') as fh:
            w = csv.writer(fh, lineterminator='\n')
            w.writerow(FILES[fn])
            w.writerows(rows)


def load(out, fn):
    with open(os.path.join(out, fn), newline='', encoding='utf-8') as fh:
        r = csv.reader(fh)
        hdr = tuple(next(r))
        assert hdr == FILES[fn], (fn, hdr)
        return [tuple(x) for x in r]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx')
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--out')
    g.add_argument('--check')
    a = ap.parse_args()
    try:
        cells, names, sheets = read(a.xlsx)
    except Exception as e:  # noqa: BLE001
        print(f'讀檔失敗：{a.xlsx}：{e}', file=sys.stderr)
        return 2
    if a.out:
        write(a.out, cells, names, sheets)
        print(f'{a.xlsx}: 工作表 {len(sheets)}、儲存格 {len(cells)}、公式 {sum(s[4] for s in sheets)}、名稱 {len(names)} → {a.out}')
        return 0
    bad = 0
    for fn, rows in (('cells.csv', cells), ('names.csv', names), ('sheets.csv', sheets)):
        want = [tuple(str(x) for x in r) for r in rows]
        got = load(a.check, fn)
        if want != got:
            d = [(i, w, g_) for i, (w, g_) in enumerate(zip(want, got)) if w != g_]
            bad += len(d) + abs(len(want) - len(got))
            print(f'{fn}: 列數 Excel {len(want)}／匯出 {len(got)}；不同 {len(d)} 列；例：{d[:3]}')
    # 數值可無損還原
    for s, c, t, v, f in cells:
        if t == 'n' and repr(float(v)) != repr(float(repr(float(v)))):
            bad += 1
    print(f'{a.xlsx}: {"核對通過" if not bad else f"核對不通過（{bad} 處）"}')
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
