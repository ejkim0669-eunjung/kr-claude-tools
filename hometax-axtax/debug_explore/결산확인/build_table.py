# -*- coding: utf-8 -*-
"""build.py 의 table·recalc 그대로(build.py 는 import 하면 실행돼서 따로 둠)."""
import sys, os, shutil, tempfile
sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import excel_batch
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
YEL, GRY = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="D9E1F2")

def table(wb, title, head, rows, widths, money=()):
    w = wb.create_sheet(title); w.append(head)
    for c in w[1]: c.font = Font(bold=True); c.fill = GRY
    for r in rows: w.append(r)
    for i, x in enumerate(widths): w.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = x
    for row in w.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if c.column in money: c.number_format = "#,##0"
    w.freeze_panes = "A2"; w.auto_filter.ref = w.dimensions; return w

def recalc(p):   # 수식 값까지 저장(엑셀 아닌 미리보기에서도 보이게). 같은 폴더가 아닌 임시본으로 바꿔치기
    t = os.path.join(tempfile.mkdtemp(), "x.xlsx"); before = [[c.value for c in r] for s in openpyxl.load_workbook(p) for r in s.iter_rows()]
    excel_batch([(p, t, 51)]); after = [[c.value for c in r] for s in openpyxl.load_workbook(t) for r in s.iter_rows()]
    strip = lambda t: [[v for v in r if v is not None] for r in t if any(v is not None for v in r)]
    assert strip(before) == strip(after), "다시 저장하며 내용이 달라짐"
    shutil.copyfile(t, p)
