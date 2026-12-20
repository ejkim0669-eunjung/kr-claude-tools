# -*- coding: utf-8 -*-
"""엑셀만: 2025 안분표를 본보기로 2026 안분표 2개를 바탕화면에 만든다 + plan_2026.json(전표 금액).
이자 = 안과 2026 일반전표 93100 '32-00032' 줄 / 전기 = 아트센터 2026 매입 한국전력공사(5일자) / 수도 = 아트센터 2026 일반전표 '수도26MM일반' 출금."""
import json, os, re, sys, openpyxl, warnings; warnings.filterwarnings("ignore"); sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"C:\Users\admin\Desktop\1. 김은정 거래처\2.개인\2025년\2025년 귀속 사업장현황신고\아이러브 안과 2025년 결산"
DESK = r"C:\Users\admin\Desktop"
J = lambda n: json.load(open(os.path.join(HERE, n), encoding="utf-8"))
amt = lambda x: int(x["mn_bungae1"] or 0) + int(x["mn_bungae2"] or 0)

# 이자: 달 → (날짜, 전표번호, 금액)
it = {}
for x in J("slip_2026.json"):
    if x["cd_acctit"] == "93100" and "32-00032" in (x["nm_remark"] or "") and x["ty_gubn"] == "3":
        assert x["month"] not in it, f"{x['month']}월 이자 줄 2개 — 멈춤"
        it[x["month"]] = (x["da_date"], x["no_acct"], amt(x))
# 전기: 아트센터 매입 한국전력공사
el = {}
for x in J("art_sb_2026.json"):
    if x["nm_trade"] == "한국전력공사":
        m = int(str(x["da_date"])[4:6]); assert m not in el, f"{m}월 전기 2건 — 멈춤"
        el[m] = (x["da_date"], int(x["mn_sum"]) - int(x["mn_vat"]), int(x["mn_vat"]))
# 전기 공급가액 칸 = 사용자가 준 아트센터 수도광열비 원장(안과 전기,수도.xlsx)의 한국전력공사 줄 달 합
#   (세금계산서 공급가액 + 같은 날 부가세 없는 작은 줄 — 2025 표 C 도 출금액−세액이었음). 04-28 '3월전기료' 줄은 4월에 넣음(짐작).
USER = r"C:\Users\admin\Downloads\안과 전기,수도.xlsx"
uc = {}
for r in openpyxl.load_workbook(USER, data_only=True).active.iter_rows(min_row=2, values_only=True):
    if r[2] == "한국전력공사" and r[0]:
        m = int(str(r[0])[:2]); uc[m] = uc.get(m, 0) + int(r[3])
assert sorted(uc) == sorted(el), f"사용자 파일 전기 달 {sorted(uc)} ≠ 매입 {sorted(el)}"
for m in el:
    assert uc[m] >= el[m][1], f"{m}월 사용자 파일 합이 공급가액보다 작음"
    el[m] = (el[m][0], uc[m], el[m][2])
# 수도: 아트센터 일반전표 출금
wt = {}
for x in J("art_gl_2026.json"):
    g = re.fullmatch(r"수도26(\d\d)일반", (x["nm_remark"] or "").strip())
    if g and x["cd_acctit"] == "10300":
        m = int(g.group(1)); assert m not in wt, f"{m}월 수도 2건 — 멈춤"
        wt[m] = (x["da_date"], amt(x))
print("이자 달", sorted(it), "전기 달", sorted(el), "수도 달", sorted(wt))

# --- 이자 표
wb = openpyxl.load_workbook(os.path.join(SRC, "아이러브안과 장기차입금 이자안분 내역.xlsx"))
ws = wb.copy_worksheet(wb["2025"]); ws.title = "2026"
for n in [s for s in wb.sheetnames if s != "2026"]: del wb[n]
for i in range(12):
    ws.cell(9 + i, 2).value = it[i + 1][2] if i + 1 in it else None
    ws.cell(9 + i, 7).value = None          # 이율 — 2026 전표 적요에 없음
r4, r5 = 1108244561 / 3640000000, 1794049314 / 3640000000   # 2025 표 C4·C5 (대출 비율 그대로)
f1 = os.path.join(DESK, "아이러브안과 장기차입금 이자안분 내역_2026.xlsx"); wb.save(f1)

# --- 전기·수도 표
wb = openpyxl.load_workbook(os.path.join(SRC, "아이러브아트센터, 안과 전기료등 안분.xlsx"))
we = wb.copy_worksheet(wb["전기료 안분 2025"]); we.title = "전기료 안분 2026"
ww = wb.copy_worksheet(wb["수도요금 안분 2025"]); ww.title = "수도요금 안분 2026"
for n in [s for s in wb.sheetnames if s not in ("전기료 안분 2026", "수도요금 안분 2026", "면적 참고")]: del wb[n]
we["A1"] = "2026년 아이러브 아트센터 전기료 발행 내역"; ww["A1"] = "2026년 아이러브 아트센터 수도료 발행 내역"
for i in range(12):
    r = 5 + i
    for c in (2, 3, 4): we.cell(r, c).value = None
    we.cell(r, 2).value = f"=C{r}+D{r}"
    if i + 1 in el: we.cell(r, 3).value, we.cell(r, 4).value = el[i + 1][1], el[i + 1][2]
    for c in (2, 3, 4): ww.cell(r, c).value = None
    ww.cell(r, 2).value = f"=C{r}+D{r}"
    if i + 1 in wt: ww.cell(r, 3).value = wt[i + 1][1]
    for s in (we, ww):                      # 2025 표 12월 줄에 빠진 수식 채움
        for c, f in ((5, f"=+F{r}+G{r}"), (6, f"=SUM(C{r}*D25/C25)"), (8, f"=+I{r}+J{r}"), (9, f"=SUM(C{r}*D23/C25)"),
                     (11, f"=+L{r}+M{r}"), (12, f"=SUM(C{r}*C21/C25)"), (14, f"=+O{r}+P{r}"), (15, f"=SUM(I{r}+L{r})")):
            s.cell(r, c).value = f
        if s is we:
            for c, f in ((7, f"=F{r}*0.1"), (10, f"=I{r}*0.1"), (13, f"=L{r}*0.1"), (16, f"=O{r}*0.1")): s.cell(r, c).value = f
f2 = os.path.join(DESK, "아이러브아트센터, 안과 전기료등 안분_2026.xlsx"); wb.save(f2)

# --- 전표 금액 (2025 전표와 같은 반올림: 안과·아트센터 반올림, 개인 = 나머지)
area = (272.89 + 105.68 + 168.04) / (272.89 + 71.27 + 105.68 + 168.04 + 168.04)   # D25/C25
plan = {"interest": [], "elec": [], "water": []}
for m, (d, no, b) in sorted(it.items()):
    a, t = round(b * r4), round(b * r5)
    plan["interest"].append(dict(m=m, date=d, no=no, total=b, ilove=a, art=t, own=b - a - t))
for m, (d, sup, vat) in sorted(el.items()):
    plan["elec"].append(dict(m=m, date=d, supply=sup, ilove=round(sup * area)))
for m, (d, tot) in sorted(wt.items()):
    plan["water"].append(dict(m=m, date=d, total=tot, ilove=round(tot * area)))
json.dump(plan, open(os.path.join(HERE, "plan_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# 자체 확인: 같은 규칙을 2025 에 쓰면 2025 전표 금액이 나와야 함
assert round(13215741 * r4) == 4023701 and round(13215741 * r5) == 6513651
assert round(1711880 * area) == 1190618 and round(345760 * area) == 240477 and round(322080 * area) == 224008
print("저장:", f1, "\n저장:", f2)
