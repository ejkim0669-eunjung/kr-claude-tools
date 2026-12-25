# -*- coding: utf-8 -*-
"""상각을 12/31 로 옮긴 뒤 두 회사 결산자료입력 엑셀 갱신(엑셀만). 피티솔루션 = 다시 읽은 위하고 값(다시읽기_피티솔루션.json)으로 Sheet1 B·C·D 를 바꿈, 두 회사 '확인할 것' 에 점검 결과 추가. 인자: 임시폴더"""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, axtax_common as cm
from openpyxl.styles import PatternFill
H = os.path.dirname(os.path.abspath(__file__)); B = r"C:\Users\admin\Desktop\2026년 귀속 결산\피티,도화구조,도화기술" + "\\"
F = {k: B + k + " 12월 귀속 결산자료입력_20261224.xlsx" for k in ("피티솔루션", "도화기술")}
ADD = {"피티솔루션": [
  ["미수금 마이너스", "12월 15일 동대구제일장식 입금 6건이 공사미수금이 아니라 미수금(120)으로 들어감. 올해 그 이름의 매출 계산서가 없어 무엇인지 확인 (현대건설 1건은 2026-12-24 공사미수금으로 고침)"],
  ["같은 매출 두 장", "4월 17일 (주)까뮤이앤씨 — 금액·품목이 같은 매출 계산서 2장. 실제 두 장인지 확인(홈택스 비교 안 함)"],
  ["12월 매출·원재료", "12월 매출이 다른 달보다 아주 적고 원재료·사무실 임차료는 0 — 12월 계산서가 들어온 뒤 다시 뽑기"]],
 "도화기술": [
  ["같은 매출 두 장", "2월 6일 (주)한원포럼건축사사무소 — 금액·품목이 같은 매출 계산서 2장. 홈택스에도 같은 매수로 있어 장부 중복은 아님, 발행이 맞는지만 확인"],
  ["12월 임차료", "사무실 임차료가 12월만 0 — 12월 계산서가 아직 안 들어옴"]]}
for k, f in F.items():
    wb = openpyxl.load_workbook(f); ws, w = wb["Sheet1"], wb["확인할 것"]
    if k == "피티솔루션":
        grid = json.load(open(os.path.join(H, "다시읽기_피티솔루션.json"), encoding="utf-8"))["grid"]
        for i, g in enumerate(grid):
            r = 3 + i; assert ws.cell(r, 1).value == g["nm_item"]
            for c, p in ((2, "p0"), (3, "p1"), (4, "p2")): ws.cell(r, c).value = g.get(p) or None; ws.cell(r, c).fill = PatternFill()
            if "9/30 전표" in str(ws.cell(r, 5).value): ws.cell(r, 5).value = ("기계장치 — " if g["nm_item"].strip().startswith("(2)") else "특허권 — " if g["nm_item"].strip().startswith("6)") else "") + "12/31 전표"
        ws["F1"] = "금액 = 위하고 결산자료입력 그대로. 감가상각비는 2026-12-31 전표로 들어 있음(9/30 전표는 지움)"
        a = wb["감가상각 안분"]; a["F2"], a["G2"], a["H2"] = "9월까지(지운 9/30 전표)", "연 상각비(12/31 전표)", "10~12월분"
        a["A1"] = "연 상각비 = 대장 9개월분 × 연 월수 ÷ 대장 월수(계산값). 2026-12-31 전표로 입력함. 고정자산관리대장은 아직 9월까지 계산 — 12월로 다시 계산해 맞춰 볼 것"
        for r in range(3, w.max_row + 1):
            if w.cell(r, 1).value == "감가상각": w.cell(r, 2).value = "12월 31일 전표로 옮겨 넣음(계산값). 고정자산대장을 12월로 다시 계산해 금액이 같은지 확인"
    have = {w.cell(r, 1).value for r in range(3, w.max_row + 1)}
    for x in ADD[k]:
        if x[0] not in have: w.append(x)
    wb.save(f)
    T = os.path.join(os.path.normpath(sys.argv[1]), k + "_calc.xlsx"); cm.excel_batch([(f, T, 51)]); z = openpyxl.load_workbook(T, data_only=True); q = z["Sheet1"]
    new = json.load(open(os.path.join(H, f"다시읽기_{k}.json"), encoding="utf-8"))["grid"]
    bad = [g["nm_item"] for i, g in enumerate(new) for c, p in ((2, "p0"), (3, "p1"), (4, "p2")) if (q.cell(3 + i, c).value or 0) != (g.get(p) or 0)]
    err = [c.coordinate for s in z for row in s.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
    y = {str(r[0]).strip(): r for r in list(z["2025 비교"].iter_rows(min_row=3, values_only=True))[:50] if r[0]}
    tx = next(g["p2"] for g in new if g["nm_item"].strip() == "8. 법인세차감전이익")
    print(k, "위하고와 다른 칸", bad or 0, "· 수식 오류", err or 0, "· 비교 시트 세전 같음", y["Ⅷ. 법인세차감전이익"][1] == tx, "·", [(r[0], round(r[1] * 100, 2)) for r in q.iter_rows(min_col=6, max_col=7, min_row=3, values_only=True) if r[0]])
aw = openpyxl.load_workbook(B + "피티솔루션_세무조정_준비상황_20261224.xlsx"); s = aw["준비상황"]
for r in range(4, s.max_row + 1):
    if s.cell(r, 2).value == "결산 감가상각": s.cell(r, 8).value = "2026-12-31 전표로 입력함(계산값). 고정자산대장을 12월로 다시 계산해 대조, 상각범위액 시부인."
aw.save(B + "피티솔루션_세무조정_준비상황_20261224.xlsx")
