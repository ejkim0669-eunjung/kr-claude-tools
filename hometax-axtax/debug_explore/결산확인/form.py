# -*- coding: utf-8 -*-
"""엑셀만: 결산자료입력을 정희농산 양식으로 다시 꾸밈(원본은 그대로, `_정희폼` 새 파일). 줄 번호·금액은 원본 그대로 → '2025 비교' 시트 수식(Sheet1!D5 …)도 그대로 맞음. 사용: python -I form.py"""
import sys, os, re
sys.path[:0] = [os.path.dirname(os.path.abspath(__file__)), r"C:\hometax-axtax"]
import core as C, openpyxl, openpyxl.worksheet.views
from copy import copy
from openpyxl.styles import Font, PatternFill
from axtax_common import excel_batch
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
B = os.path.join(DESK, "2026년 귀속 결산", "피티,도화구조,도화기술")
JH = os.path.join(DESK, r"1. 김은정 거래처\1.법인\2026년 법인자료\정희농산\정희농산 12월 귀속 결산자료입력_20261224_1020.xlsx")
KEY = {"s": r" 1\. 매출액", "c": r" 2\. 매출원가", "g": r" 3\. 매출총이익", "p": r" 4\. 판매비", "o": r" 5\. 영업이익", "i": r" 6\. 영업외 ?수익", "x": r" 7\. 영업외 ?비용", "t": r" 8\. 법인세차감전", "a": r" 9\. 법인세등"}

def put(ws, at, v, src):
    c = ws[at]; c.value = v; c._style = copy(src._style)
    c.font, c.fill, c.border, c.alignment, c.number_format = copy(src.font), copy(src.fill), copy(src.border), copy(src.alignment), src.number_format

def make(f, extra=None):
    J = openpyxl.load_workbook(JH)["Sheet1"]
    src = os.path.join(B, f"{f} 12월 귀속 결산자료입력_20261224.xlsx"); out = src.replace(".xlsx", "_정희폼.xlsx")
    wb = openpyxl.load_workbook(src); ws = wb["Sheet1"]; v25 = {}
    for r in wb["2025 비교"].iter_rows(min_row=3): v25.setdefault(C.s(r[0].value)[:1], r[2].value)     # 아래쪽 원가명세에도 Ⅱ·Ⅴ·Ⅷ 이 또 나옴 → 첫 줄(손익)만
    assert v25["Ⅰ"] - v25["Ⅱ"] == v25["Ⅲ"] and v25["Ⅲ"] - v25["Ⅳ"] == v25["Ⅴ"] and v25["Ⅴ"] + v25["Ⅵ"] - v25["Ⅶ"] == v25["Ⅷ"], "2025년 손익 안 맞음"
    old = {(r[0].row, k): C.n(r[k].value) for r in ws.iter_rows(min_row=3, max_col=4) for k in (1, 2, 3)}
    memo = {r[0].row: C.s(r[4].value) for r in ws.iter_rows(min_row=3) if r[4].value and "위하고 결산금액" not in C.s(r[4].value)}
    note = C.s(ws["F1"].value)
    for r in ws.iter_rows(min_row=1, min_col=5, max_col=10):
        for c in r: c.value = None; c.style = "Normal"
    last = ws.max_row; R = {}
    for r in range(3, last + 1):
        lab = str(ws.cell(r, 1).value); sp = len(lab) - len(lab.lstrip()); m = 3 if sp <= 2 else 4 if sp <= 5 else 12   # 정희농산의 큰 줄/중간 줄/세부 줄
        for k, p in KEY.items():
            if re.match(p, lab): R[k] = r
        put(ws, f"A{r}", lab, J[f"A{m}"])
        for col in "BCD":
            v = C.n(ws[f"{col}{r}"].value); put(ws, f"{col}{r}", v, J[f"B{m}" if col == "B" else f"C{m}"]); ws[f"{col}{r}"].number_format = "#,##0"
        ws.row_dimensions[r].height = 21
    assert set(R) == set(KEY), (f, set(KEY) - set(R))
    for a, v in zip("ABCD", ("과목", "결산분개", "결산정리사항", "결산금액(합계)")): put(ws, f"{a}2", v, J[f"{a}2"])
    for a in "ABCD": put(ws, f"{a}1", None, J[f"{a}1"])
    ws["A1"].value = f"{f} 2026.12.24 조회"; ws.merge_cells("A1:D1"); ws.row_dimensions[1].height = 25.8; ws.row_dimensions[2].height = 46.5
    for k, w in J.column_dimensions.items(): ws.column_dimensions[k].width = w.width
    ws.column_dimensions["A"].width = 38
    s, c, g, p, o, i, x, t, a = (R[k] for k in "scgpoixta")
    if C.n(ws[f"D{c}"].value):            # 원가 있는 회사만 원가율 줄
        put(ws, f"E{c}", f"={v25['Ⅱ']}/{v25['Ⅰ']}", J["E5"]); put(ws, f"F{c}", "2025년 원가율", J["F5"])
        put(ws, f"H{c}", f"=SUM(D{s}*E{c})", J["H5"]); put(ws, f"I{c}", f"=SUM(H{c}-D{c})", J["H5"]); put(ws, f"J{c}", "2025년 원가율 기준과의 차이 (참고용)", J["I40"])
        put(ws, f"E{c+1}", f"=SUM(D{c}/D{s})", J["E6"]); put(ws, f"F{c+1}", "현재 원가율", J["F6"])
    put(ws, f"E{g}", f"=SUM(D{s}-D{c})", J["E9"]); put(ws, f"E{o}", f"=SUM(E{g}-D{p})", J["E32"])
    put(ws, f"F{o}", f"=SUM(E{o}/D{s})", J["E5"]); put(ws, f"G{o}", "영업이익율", J["F6"])
    put(ws, f"E{o+1}", "2025년영업이익율", J["E41"]); put(ws, f"F{o+1}", f"={v25['Ⅴ']}/{v25['Ⅰ']}", J["F41"])
    put(ws, f"E{t}", f"=SUM(E{o}+D{i}-D{x})", J["E40"]); put(ws, f"F{t}", f"=SUM(E{t}/D{s})", J["F40"]); put(ws, f"G{t}", "예상 이익율", J["G40"])
    put(ws, f"E{a}", "2025년이익율 ", J["E41"]); put(ws, f"F{a}", f"={v25['Ⅷ']}/{v25['Ⅰ']}", J["F41"]); put(ws, f"G{a}", f"=SUM(D{s}*F{a})", J["G41"])
    put(ws, "J1", note, J["I40"])
    for r, v in memo.items(): put(ws, f"J{r}", v, J["I40"])
    ws.column_dimensions["E"].width = 18; ws.views = openpyxl.worksheet.views.SheetViewList(); ws.freeze_panes = "A3"; ws.print_area = f"A1:J{last}"
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    if extra: wb["확인할 것"].append(list(extra)); wb["확인할 것"].cell(wb["확인할 것"].max_row, 2)._style = copy(wb["확인할 것"]["B3"]._style)
    tmp = out.replace(".xlsx", "_t.xlsx"); wb.save(tmp)
    if os.path.exists(out): os.remove(out)          # 이 스크립트가 만든 앞 결과만
    excel_batch([(tmp, out, 51)]); os.remove(tmp)
    v = openpyxl.load_workbook(out, data_only=True); w = v["Sheet1"]
    assert all(C.n(w.cell(r, k + 1).value) == n for (r, k), n in old.items()), "금액이 원본과 다름"
    assert not [1 for q in v for r in q.iter_rows() for z in r if isinstance(z.value, str) and z.value.startswith("#")], "엑셀 오류"
    assert C.n(w[f"E{t}"].value) == C.n(w[f"D{t}"].value) and C.n(w[f"E{o}"].value) == C.n(w[f"D{o}"].value), "이익 계산이 위하고와 다름"
    print(f, os.path.basename(out), "줄", last, "금액 원본과 같음, 이익 계산 = 위하고 / 이익율", round(w[f"F{t}"].value * 100, 2), "2025", round(w[f"F{a}"].value * 100, 2))
    return out

if __name__ == "__main__":
    for f in ("도화기술", "피티솔루션"): make(f)
