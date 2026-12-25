# -*- coding: utf-8 -*-
"""엑셀만: 비교 엑셀에 '매입 카드'·'카드 공제 구분 다름' 시트 추가(다시 돌리면 두 시트만 새로). 자료 = buy_card.py·read_card.py json. 저장 뒤 엑셀 재계산 재검사."""
import sys, os, json, tempfile, shutil
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import settlement_check_axtax as S, axtax_common as cm
HERE = os.path.dirname(os.path.abspath(__file__)); DAY = "20261224"
J = lambda f: json.load(open(os.path.join(HERE, f), encoding="utf-8")); n = lambda v: round(float(v or 0))
M, R = J(f"매입카드_{DAY}.json"), J("자동전표_카드.json"); Q = list(M); q = lambda r: Q[(int(str(r["da_sbook"])[4:6]) - 1) // 3]
L = [x for x in J(f"위하고_{DAY}.json")["lines"] if x.get("ty_col") is None and x["ty_mth"] == 2]
g = lambda r: (str(r["ty_gongjea"]), str(r["ty_mth2"]))
r57 = {k: sum(n(x["mn_total"]) for x in R if q(x) == k and g(x)[1] == "57") for k in Q}
# 사용일 분기(자동전표)와 신고 분기(매입매출장 dm_gubun)가 다른 줄 = 분기 사이 이월, 한 해 합은 같아야 함
qm = lambda ym: Q[(int(str(ym)[4:6]) - 1) // 3]; C57 = [x for x in L if x["ty_mth2"] == 57]
move = [x for x in C57 if qm(x["da_date"]) != qm(x["dm_gubun"])]; assert sum(r57.values()) == sum(sum(M[k]["wh"]["card"]) for k in Q), "한 해 57 합이 다름"
gap = {k: sum(M[k]["wh"]["card"]) - r57[k] for k in Q}
for k in Q: assert gap[k] == sum(n(x["mn_sum"]) * ((qm(x["dm_gubun"]) == k) - (qm(x["da_date"]) == k)) for x in move), f"{k} 분기 이월 줄로 설명 안 됨"
B, G, Y = Font(bold=True), PatternFill("solid", fgColor="D9E1F2"), PatternFill("solid", fgColor="FFFF00")
th = Side(style="thin", color="BFBFBF"); BOX = Border(left=th, right=th, top=th, bottom=th)
out = os.path.join(S.DESKTOP, f"피티솔루션_홈택스_위하고_비교_{DAY}.xlsx"); wb = openpyxl.load_workbook(out)
for t in ("매입 카드", "카드 공제 구분 다름"):
    if t in wb.sheetnames: del wb[t]
def head(w, r, cols):
    for c, t in enumerate(cols, 1): x = w.cell(r, c, t); x.font, x.fill, x.border, x.alignment = B, G, BOX, Alignment(horizontal="center", vertical="center", wrap_text=True)
def put(w, r, vals, y=False):
    for c, v in enumerate(vals, 1):
        x = w.cell(r, c, v); x.border = BOX
        if y: x.fill = Y
        if isinstance(v, int) or str(v).startswith("="): x.number_format = "#,##0"
w = wb.create_sheet("매입 카드"); w["A1"] = "매입 카드·현금영수증 비교 (홈택스 통합조회 매입항목 = 국세청 공제대상만 / 위하고 = 57.카과·61.현과)"; w["A1"].font = Font(bold=True, size=13)
head(w, 3, ["구분", "기간", "홈택스 공급가액", "홈택스 세액", "위하고 건수", "위하고 공급가액", "위하고 세액", "공급가액 차이\n(홈택스-위하고)", "세액 차이\n(홈택스-위하고)", "비고"])
r = 4
for key, lab, t in (("card", "사업용 신용카드", 57), ("cash", "현금영수증", 61)):
    for k in Q:
        h, v = M[k]["ht"][key], M[k]["wh"][key]; a, b = map(int, k[:-1].split("~"))
        cnt = sum(x["ty_mth2"] == t and a <= int(str(x["dm_gubun"])[4:6]) <= b for x in L)
        note = ("홈택스 자료 미완성(진행 중 분기)" if a == 10 else "아래 표 참고(공제 구분이 서로 다름)" if key == "card" and h != v else "홈택스 통합조회에 없음 — 공제 대상 현금영수증인지 확인" if h != v else "같음")
        put(w, r, [lab, k, *h, cnt, *v, f"=C{r}-F{r}", f"=D{r}-G{r}", note], h != v); r += 1
r += 1; w.cell(r, 1, "카드 차이 풀이 (부가세 포함 금액, 위하고 자동전표 신용카드 건별)").font = B; r += 1
head(w, r, ["기간", "① 홈택스 합계", "② 국세청 공제·위하고 공제", "③ 국세청 공제·위하고 불공제", "③ 건수", "④ 국세청 불공제·위하고 공제", "④ 건수", "⑤ 위하고 카드 공제 합계 (②+④, 사용일 기준)", "못 푼 차이 (①-②-③)", "비고"]); r += 1
r1 = r; s = lambda k, a, b: [x for x in R if q(x) == k and g(x) == (a, b)]; tt = lambda X: sum(n(x["mn_total"]) for x in X)
left = {}
for k in Q:
    A0, A, C = s(k, "1", "57"), s(k, "1", "3"), s(k, "2", "57"); left[k] = sum(M[k]["ht"]["card"]) - tt(A0) - tt(A)
    assert tt(A0) + tt(C) == r57[k]
    put(w, r, [k, sum(M[k]["ht"]["card"]), tt(A0), tt(A), len(A), tt(C), len(C), f"=C{r}+F{r}", f"=B{r}-C{r}-D{r}", "전부 설명됨" if not left[k] else "어느 건인지 못 찾음"], bool(left[k])); r += 1
put(w, r, ["합계"] + [f"=SUM({c}{r1}:{c}{r-1})" for c in "BCDEFGHI"] + [None]); r += 2
last = max(str(x["da_sbook"]) for x in R)
for t in ["[볼 것]", f"카드 공제로 넣은 줄 가운데 국세청 분류가 불공제인 것이 {sum(g(x) == ('2', '57') for x in R)}건으로 대부분 — 식대·주유·편의점 등. 공제 근거(사업 관련·승용차 주유 아님·간이과세자 아님) 확인 필요.",
          f"사용일 분기와 신고 분기가 다른 줄 {len(move)}건 — 늦게 넣어 다음 분기 신고에 들어간 것으로 보임(짐작). 한 해 합은 같음.",
          f"위하고 카드 자료 마지막 날짜 {last[:4]}-{last[4:6]}-{last[6:]} — 12월 카드 사용분이 아직 없음(결산 전 수집 필요).",
          "③ 국세청은 공제, 장부는 불공제: 접대비·차량 관련은 불공제가 맞을 수 있음. 교육훈련비·소모품비·통신비·지급수수료는 공제 가능 여부 확인.",
          "④ 국세청은 불공제, 장부는 공제: 국세청 분류는 업종 기준 기본값이라 사업 관련이면 공제 가능. 복리후생비(식대·편의점)·지급수수료(결제대행) 증빙 확인.",
          "★ 먼저 볼 것: 11월 17일 삼성화재 보험료 2건이 카드 공제(부가세 있음)로 들어감 — 보험료는 면세라 공제 대상이 아님. 2기 확정 신고 전이라 신고 전에 고칠 수 있음.",
          "1~9월은 이미 신고한 기간 — 매입매출 전표를 고치지 말 것."]: w.cell(r, 1, t); r += 1
w2 = wb.create_sheet("카드 공제 구분 다름"); head(w2, 1, ["구분", "일자", "분기", "가맹점", "계정", "품명", "업종", "합계(부가세 포함)", "부가세 상당액"])
X = sorted([x for x in R if g(x) in (("1", "3"), ("2", "57"))], key=lambda x: (g(x), str(x["da_sbook"])))
for i, x in enumerate(X, 2):
    d = str(x["da_sbook"]); put(w2, i, ["③ 국세청 공제·위하고 불공제" if g(x)[0] == "1" else "④ 국세청 불공제·위하고 공제", f"{d[:4]}-{d[4:6]}-{d[6:]}", q(x), x["nm_trade"], x["nm_acctit_cha"], x["nm_remark"], x.get("bizcate"), n(x["mn_total"]), n(x["mn_vat"]) or round(n(x["mn_total"]) / 11)])
w2.auto_filter.ref = f"A1:I{len(X)+1}"; w2.freeze_panes = "A2"; w.row_dimensions[3].height = 32
for ws, wd in ((w, (18, 16, 18, 18, 11, 18, 14, 18, 18, 36)), (w2, (30, 12, 10, 34, 26, 34, 28, 18, 15))):
    for i, v in enumerate(wd): ws.column_dimensions["ABCDEFGHIJ"[i]].width = v
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
for c in wb["비교"]["A"]:
    if str(c.value).startswith("매입 카드(57"): c.value = "매입 카드·현금영수증은 '매입 카드' 시트에 따로 비교함."
tmp = out + ".tmp.xlsx"; wb.save(tmp); shutil.move(tmp, out)
with tempfile.TemporaryDirectory() as t:
    cp = os.path.join(t, "계산.xlsx"); cm.excel_batch([(out, cp, 51)]); b = openpyxl.load_workbook(cp, data_only=True); v = b["매입 카드"]
    ok1 = all((v.cell(4 + i, 8).value, v.cell(4 + i, 9).value) == tuple(a - c for a, c in zip(M[k]["ht"][key], M[k]["wh"][key])) for i, (key, k) in enumerate((key, k) for key in ("card", "cash") for k in Q))
    ok2 = [v.cell(r1 + i, 9).value for i in range(4)] == list(left.values()) and [v.cell(r1 + i, 8).value for i in range(4)] == [r57[k] for k in Q]
    n2 = b["카드 공제 구분 다름"].max_row - 1; b.close()
print("시트", wb.sheetnames, "| 차이칸", ok1, "풀이칸", ok2, "구분다름", n2, len(X), "수식 오류", S.excel_errors(out), "| 못 푼 차이", {k: len(str(abs(x))) if x else 0 for k, x in left.items()})
