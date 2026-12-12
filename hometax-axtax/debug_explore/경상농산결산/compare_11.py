# -*- coding: utf-8 -*-
"""11월 결산자료 파일에 '홈택스대조' 시트 추가: 홈택스 1~11월(합계표 월별 + 카드·현금 0건 확인) ↔ 위하고 결산자료입력 누계.
Sheet1 은 건드리지 않음(저장 뒤 Sheet1 값·수식이 저장 전과 같은지 재검사)."""
import sys, os, json, shutil, openpyxl
sys.path.insert(0, r"C:\hometax-axtax")
from openpyxl.styles import Font, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
DST = r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인\2026년 법인자료\경상농산\경상농산 11월 귀속 결산자료입력_20261207.xlsx"
inv = json.load(open(os.path.join(HERE, "inv", "합계표_20261207.json"), encoding="utf-8"))
grid = {r["nm_item"].strip(): r for r in json.load(open(os.path.join(HERE, "grid_11.json"), encoding="utf-8"))["rows"]}
assert len(inv) == 44, len(inv)
M = range(1, 12)
amt = lambda k, m: inv[f"{k}|{m:02d}"]["공급가액"]
cnt = lambda k, m: inv[f"{k}|{m:02d}"]["매수"]
KINDS = ["전자계산서|매출", "전자세금계산서|매출", "전자계산서|매입", "전자세금계산서|매입"]
w_sales = grid["상품매출"]["p1"]; w_buy = grid["(2). 당기 상품 매입액"]["p1"]

wb = openpyxl.load_workbook(DST)
before = {c.coordinate: c.value for row in wb["Sheet1"].iter_rows() for c in row}
if "홈택스대조" in wb.sheetnames: del wb["홈택스대조"]
ws = wb.create_sheet("홈택스대조")
B = Font(bold=True); Y = PatternFill("solid", fgColor="FFFF00")
ws.append(["경상농산 홈택스 ↔ 위하고 대조 (2026.1~11월, 2026.12.7 조회)"]); ws["A1"].font = B
ws.append(["홈택스: 전자(세금)계산서 합계표조회 월별 총합계(공급가액). 신용카드·판매대행 매출, 현금영수증 매출 = 1~11월 0건(화면 '조회된 결과가 없습니다')."])
ws.append(["통합조회는 '조회권한이 없습니다' — 사업용카드·현금영수증 매입은 홈택스에서 못 받음."])
ws.append([])
ws.append(["월"] + sum([[k.replace("|", " ") + " 매수", k.replace("|", " ") + " 공급가액"] for k in KINDS], []))
for c in ws[5]: c.font = B
for m in M:
    ws.append([f"{m}월"] + sum([[cnt(k, m), amt(k, m)] for k in KINDS], []))
ws.append(["합계"] + sum([[f"=SUM({l}6:{l}16)" for l in (openpyxl.utils.get_column_letter(2 + 2 * i), openpyxl.utils.get_column_letter(3 + 2 * i))] for i in range(4)], []))
for c in ws[17]: c.font = B
h_sales = sum(amt("전자계산서|매출", m) + amt("전자세금계산서|매출", m) for m in M)
h_buy = sum(amt("전자계산서|매입", m) for m in M)
ws.append([])
ws.append(["항목", "홈택스", "위하고(결산자료입력 누계)", "차이(위하고-홈택스)", "참고"]); ws.cell(19, 1).font = B
ws.append(["매출: 계산서+세금계산서+카드(0)+현금영수증(0) ↔ 상품매출", "=C17+E17", w_sales, "=C20-B20", "11월분 계산서 발행이 아직 적음(홈택스 11월 1건)"])
ws.append(["매입: 계산서 ↔ 당기 상품 매입액", "=G17", w_buy, "=C21-B21", "세금계산서 매입은 상품 아닌 비용일 수 있어 따로(I17)"])
for r in (20, 21):
    for col in "BCD": ws[f"{col}{r}"].number_format = "#,##0"
for row in ws.iter_rows(min_row=6, max_row=17, min_col=2):
    for c in row: c.number_format = "#,##0"
# 월별 추적: 위하고 매입매출장(SABK0116) 전표 ↔ 홈택스 (wehago_buy.py 가 저장한 응답)
import collections, wehago_card_cash_match_axtax as wc
wr = json.load(open(os.path.join(HERE, "inv", "위하고_매입매출장.json"), encoding="utf-8"))["rows"]
wm = collections.defaultdict(int); wacc = collections.defaultdict(lambda: collections.defaultdict(int))
for r in wr:
    if r.get("ty_col") is not None: continue
    m = int(wc.month_of(r["dm_gubun"])[5:])
    if m > 11: continue
    key = {(1, None): "매출"}.get((r["ty_mth"], None)) if r["ty_mth"] == 1 else {53: "계산서매입", 54: "세금계산서매입"}.get(r["ty_mth2"])
    if key: wm[(key, m)] += round(r["mn_mnam"] or 0)
    if r["ty_mth"] == 2 and r["ty_mth2"] == 53: wacc[r["nm_acctit"]][m] += round(r["mn_mnam"] or 0)
ws.append([])
ws.append(["월별 추적 — 위하고 매입매출장 전표(공급가액) ↔ 홈택스. 차이 = 홈택스 - 위하고"]); ws.cell(ws.max_row, 1).font = B
ws.append(["월", "매출 홈택스", "매출 위하고", "차이", "계산서매입 홈택스", "계산서매입 위하고(53.면세)", "차이",
           "세금계산서매입 홈택스", "세금계산서매입 위하고(54.불공)", "차이", "53 중 상품", "53 중 상품 아닌 계정"])
for c in ws[ws.max_row]: c.font = B
r0 = ws.max_row + 1
for m in M:
    r = ws.max_row + 1
    hs = amt("전자계산서|매출", m) + amt("전자세금계산서|매출", m)
    other = sum(v[m] for k, v in wacc.items() if k != "상품")
    ws.append([f"{m}월", hs, wm[("매출", m)], f"=B{r}-C{r}", amt("전자계산서|매입", m), wm[("계산서매입", m)], f"=E{r}-F{r}",
               amt("전자세금계산서|매입", m), wm[("세금계산서매입", m)], f"=H{r}-I{r}", wacc["상품"][m], other])
r1 = ws.max_row
ws.append(["합계"] + [f"=SUM({openpyxl.utils.get_column_letter(i)}{r0}:{openpyxl.utils.get_column_letter(i)}{r1})" for i in range(2, 13)])
for row in ws.iter_rows(min_row=r0, max_row=ws.max_row, min_col=2):
    for c in row: c.number_format = "#,##0"
ws.append(["53.면세 중 상품 아닌 계정: " + ", ".join(f"{k} {sum(1 for r in wr if r.get('ty_col') is None and r.get('ty_mth2') == 53 and r['nm_acctit'] == k and int(wc.month_of(r['dm_gubun'])[5:]) <= 11)}건" for k in wacc if k != "상품")
           + " → 결산 상품매입과의 차이는 이 계정 금액(L열 합계)."])
ws.cell(ws.max_row, 1).fill = Y
ws.column_dimensions["A"].width = 52
for l in "BCDEFGHI": ws.column_dimensions[l].width = 18
tmp = DST + ".tmp.xlsx"; wb.save(tmp); shutil.move(tmp, DST)

# 재검사
wb2 = openpyxl.load_workbook(DST); s1, s2 = wb2["Sheet1"], wb2["홈택스대조"]
bad = [k for k, v in before.items() if s1[k].value != v]
for m in M:
    for i, k in enumerate(KINDS):
        if s2.cell(5 + m, 2 + 2 * i).value != cnt(k, m) or s2.cell(5 + m, 3 + 2 * i).value != amt(k, m): bad.append(f"{m}월 {k}")
if s2["C20"].value != w_sales or s2["C21"].value != w_buy: bad.append("위하고 값")
for m in M:   # 월별 추적 칸 다시 읽어 대조
    row = r0 + m - 1
    if s2.cell(row, 3).value != wm[("매출", m)] or s2.cell(row, 6).value != wm[("계산서매입", m)] or s2.cell(row, 9).value != wm[("세금계산서매입", m)]:
        bad.append(f"월별 {m}월")
if sum(s2.cell(r0 + m - 1, 11).value for m in M) != w_buy: bad.append("53 상품 합 ≠ 결산 상품매입")
if sum(s2.cell(r0 + m - 1, 12).value for m in M) != h_buy - w_buy: bad.append("상품 아닌 계정 합 ≠ 매입 차이")
print("재검사:", "통과" if not bad else bad)
d1, d2 = w_sales - h_sales, w_buy - h_buy
dig = lambda v: f"{'+' if v >= 0 else '-'}{len(str(abs(v)))}자리" if v else "0(같음)"
print("매출 차이(위하고-홈택스):", dig(d1), "/ 매입 차이:", dig(d2))
