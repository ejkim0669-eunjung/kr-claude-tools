# -*- coding: utf-8 -*-
"""경상농산 결산자료입력: 10월 파일을 본보기로 11월 파일 만들기.
값 = 위하고 결산자료입력(SACL0101) 그리드 읽은 grid_11.json (p0 결산분개, p1 결산정리사항, p2 결산금액).
과목 이름이 본보기 A열과 줄마다 같아야만 씀. 계산식(E~J)은 그대로. 저장 뒤 다시 열어 대조."""
import sys, json, os, shutil, openpyxl
sys.stdout.reconfigure(encoding="utf-8")
D = r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인\2026년 법인자료\경상농산"
SRC = os.path.join(D, "경상농산 10월 귀속 결산자료입력_20261104.xlsx")
DST = os.path.join(D, "경상농산 11월 귀속 결산자료입력_20261207.xlsx")
GRID = os.path.join(os.path.dirname(os.path.abspath(__file__)), "grid_11.json")
rows = json.load(open(GRID, encoding="utf-8"))["rows"]
num = lambda v: v if isinstance(v, (int, float)) else 0

if os.path.exists(DST): sys.exit("이미 있음 — 안 덮어씀")
wb = openpyxl.load_workbook(SRC); ws = wb.active
if ws.max_row - 2 != len(rows): sys.exit(f"줄 수 다름 본보기 {ws.max_row-2} / 위하고 {len(rows)}")
for i, r in enumerate(rows):
    a = ws.cell(3 + i, 1).value
    if a != r["nm_item"]: sys.exit(f"{3+i}행 과목 다름: {a!r} / {r['nm_item']!r}")
for i, r in enumerate(rows):
    for col, k in ((2, "p0"), (3, "p1"), (4, "p2")):
        ws.cell(3 + i, col).value = num(r.get(k))
ws["A1"] = "경상농산 2026.12.7 조회"
ws["J5"] = "11월분 매출 발행 해야할 금액"
tmp = DST + ".tmp.xlsx"; wb.save(tmp); shutil.move(tmp, DST)

# 재검사: 저장본 ↔ 위하고 값, 본보기 ↔ 저장본(값 칸 말고 전부 같은지)
a, b = openpyxl.load_workbook(DST).active, openpyxl.load_workbook(SRC).active
bad = []
for i, r in enumerate(rows):
    for col, k in ((2, "p0"), (3, "p1"), (4, "p2")):
        if a.cell(3 + i, col).value != num(r.get(k)): bad.append(f"{a.cell(3+i,col).coordinate} 값")
for row in b.iter_rows():
    for c in row:
        if c.row >= 3 and c.column in (2, 3, 4) or c.coordinate in ("A1", "J5"): continue
        if a[c.coordinate].value != c.value: bad.append(f"{c.coordinate} 본보기와 다름")
if a.max_row != b.max_row or a.max_column != b.max_column: bad.append("크기 다름")
print("저장:", DST)
print("재검사:", "통과" if not bad else bad)
