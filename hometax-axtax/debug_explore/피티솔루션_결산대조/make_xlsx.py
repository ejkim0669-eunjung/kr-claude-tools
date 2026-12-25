# -*- coding: utf-8 -*-
"""엑셀만: run.py 가 저장한 위하고·홈택스 json → 바탕화면 피티솔루션_홈택스_위하고_비교_YYYYMMDD.xlsx (시트 비교·차이 전표·매입 계정별), 저장 뒤 재검사."""
import sys, os, json, glob, itertools, collections
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import settlement_check_axtax as S, wehago_card_cash_match_axtax as wc
HERE = os.path.dirname(os.path.abspath(__file__))
wf = sorted(glob.glob(os.path.join(HERE, "위하고_*.json")))[-1]; day = wf[-13:-5]
d = json.load(open(wf, encoding="utf-8")); ht = json.load(open(os.path.join(HERE, f"홈택스_{day}.json"), encoding="utf-8"))
L = [x for x in d["lines"] if x.get("ty_col") is None]
mo = lambda x: int(wc.month_of(x["dm_gubun"])[5:]); n = lambda v: round(v or 0)
cc = S.card_cash("피티솔루션", 12, 2026); assert not cc["card"] or not sum(cc["card"].values()); assert not sum(cc["cash"].values())
assert not [x for x in L if x["ty_mth"] == 1 and x["ty_mth2"] in S.CARD_T | S.CASH_T]
B, G, Y = Font(bold=True), PatternFill("solid", fgColor="D9E1F2"), PatternFill("solid", fgColor="FFFF00")
th = Side(style="thin", color="BFBFBF"); BOX = Border(left=th, right=th, top=th, bottom=th)
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "비교"
D = f"{day[:4]}.{day[4:6]}.{day[6:]}"
ws["A1"] = f"피티솔루션 홈택스·위하고 비교 (2026.1~12월, {D} 조회)"; ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "홈택스 = 전자(세금)계산서 합계표조회 / 위하고 = 매입매출장. 12월은 진행 중(조회일까지). 노란색 = 다름"
def head(w, r, cols):
    for c, t in enumerate(cols, 1):
        x = w.cell(r, c, t); x.font, x.fill, x.border, x.alignment = B, G, BOX, Alignment(horizontal="center", vertical="center", wrap_text=True)
head(ws, 4, ["구분", "기간", "홈택스 매수", "위하고 매수", "홈택스 공급가액", "위하고 공급가액", "공급가액 차이\n(홈택스-위하고)", "홈택스 세액", "위하고 세액", "세액 차이\n(홈택스-위하고)", "결과"])
r, miss, chk = 5, [], []
for c in S.CLSF:
    for g in S.GUBUN:
        r0 = r
        for k, v in sorted((k, v) for k, v in ht.items() if k.startswith(f"{c}|{g}|")):
            a, b = map(int, k.split("|")[2].split("-"))
            W = [x for x in L if x["ty_mth"] == (1 if g == "매출" else 2) and x["ty_mth2"] in S.TYPES[(c, g)] and a <= mo(x) <= b]
            wa, wv = sum(n(x["mn_mnam"]) for x in W), sum(n(x["mn_vat"]) for x in W); hv = v.get("세액") or 0
            same = (v["매수"], v["공급가액"], hv) == (len(W), wa, wv)
            if not same:   # 차이와 매수·공급가액·세액이 모두 같은 전표 묶음 — 하나뿐일 때만 원인으로 적음
                m = len(W) - v["매수"]
                if m < 0 and (wa, wv) == (v["공급가액"], hv): why = f"매수만 다름 — 홈택스 {-m}매 많음(합계 0)"
                else:
                  why = f"다름 — 위하고에만 {m}건"
                  hit = [s for s in itertools.combinations(W, m) if sum(n(x["mn_mnam"]) for x in s) == wa - v["공급가액"] and sum(n(x["mn_vat"]) for x in s) == wv - hv] if 0 < m <= 3 else []
                  if len(hit) > 1: print(k, "후보", [[(x["nm_trade"], x.get("cd_elckind")) for x in s] for s in hit]); hit = [s for s in hit if all(x.get("cd_elckind") != "1" for x in s)]   # 전자 표시 없는 줄 묶음 우선
                  if len(hit) != 1: raise SystemExit(f"{k}: 차이 원인 묶음 {len(hit)}개 — 사람 확인")
                  miss += [(f"{c} {g}", x) for x in hit[0]]
            vals = [f"{c} {g}", f"{a}월" if a == b else f"{a}~{b}월", v["매수"], len(W), v["공급가액"], wa, f"=E{r}-F{r}", hv, wv, f"=H{r}-I{r}", "같음" if same else why]
            for i, t in enumerate(vals, 1):
                ws.cell(r, i, t).border = BOX
                if not same: ws.cell(r, i).fill = Y
            chk.append((r, wa - v["공급가액"], wv - hv)); r += 1
        for i, t in enumerate([f"{c} {g} 합계", "1~12월"] + [f"=SUM({q}{r0}:{q}{r-1})" for q in "CDEFGHIJ"] + [None], 1):
            x = ws.cell(r, i, t); x.font, x.border, x.fill = B, BOX, PatternFill("solid", fgColor="F2F2F2")
        r += 1
for t in ("신용카드·판매대행 매출", "현금영수증 매출"):
    for i, x in enumerate([t, "1~12월", 0, 0, 0, 0, 0, 0, 0, 0, "같음 (양쪽 자료 없음)"], 1): ws.cell(r, i, x).border = BOX
    r += 1
sales = next(x["p2"] for x in d["grid"] if x["nm_item"].strip().startswith("1. 매출액")); wsales = sum(n(x["mn_mnam"]) for x in L if x["ty_mth"] == 1)
r += 1; head(ws, r, ["결산자료입력 비교", "기간", "", "", "결산 매출액", "매입매출장 매출", "차이", "", "", "", "결과"]); r += 1
for i, x in enumerate(["매출액", "1~12월", None, None, n(sales), wsales, f"=E{r}-F{r}", None, None, None, "같음" if n(sales) == wsales else "다름"], 1): ws.cell(r, i, x).border = BOX
r += 2
buy = [x for x in L if x["ty_mth"] == 2 and x["ty_mth2"] in (57, 61)]
c57, c61 = (sum(x["ty_mth2"] == t for x in buy) for t in (57, 61))
for t in ["[참고]", "12월 차이 6건은 12월 23~24일 발행분 — 홈택스에 아직 안 올라온 것으로 짐작. 며칠 뒤 다시 조회.",
          "3월 차이 2건은 부흥운송설비 — 위하고에 전자 표시가 없어 종이계산서로 보임(짐작). 종이계산서 원본이 있으면 문제없음.",
          "8월 매출은 홈택스가 2매 많고 금액은 같음(7·8·9월 따로 조회) — 발행하고 전액 취소한 한 쌍으로 보임(짐작). 홈택스 목록에서 어느 건인지 확인.",
          "매입 카드(57.카과) 는 '매입 카드' 시트에 따로 비교함."]: ws.cell(r, 1, t); r += 1
w2 = wb.create_sheet("차이 전표"); head(w2, 1, ["구분", "일자", "거래처", "품명", "공급가액", "세액", "합계", "상태"])
for g, x in miss: w2.append([g, f"{str(x['da_date'])[:4]}-{str(x['da_date'])[4:6]}-{str(x['da_date'])[6:]}", x["nm_trade"], x["nm_good"], n(x["mn_mnam"]), n(x["mn_vat"]), n(x["mn_sum"]), "위하고에 있음 / 홈택스 전자 합계표에 없음 — " + ("오늘·어제 발행분, 아직 반영 전(짐작)" if str(x["da_date"]) >= "20261223" else "위하고에 전자 표시가 없음, 종이계산서로 보임(짐작)" if x.get("cd_elckind") != "1" else "확인 필요")])
w3 = wb.create_sheet("매입 계정별"); head(w3, 1, ["유형", "계정", "거래처", "건수", "공급가액", "세액", "달"])
acc = collections.defaultdict(list)
for x in L:
    if x["ty_mth"] == 2 and x["ty_mth2"] not in (57, 61): acc[(f"{x['ty_mth2']}.{x['nm_mth2']}", x["nm_acctit"], x["nm_trade"])].append(x)
for k, xs in sorted(acc.items(), key=lambda t: tuple(map(str, t[0]))): w3.append([*k, len(xs), sum(n(x["mn_mnam"]) for x in xs), sum(n(x["mn_vat"]) for x in xs), ",".join(map(str, sorted({mo(x) for x in xs})))])
e = w3.max_row; w3.append(["합계", None, None] + [f"=SUM({q}2:{q}{e})" for q in "DEF"] + [None])
for c in w3[e + 1]: c.font = B
for w, wd in ((ws, (26, 11, 10, 10, 18, 18, 17, 16, 16, 16, 24)), (w2, (20, 13, 30, 46, 16, 14, 16, 36)), (w3, (14, 24, 36, 8, 16, 14, 24))):
    for i, x in enumerate(wd): w.column_dimensions["ABCDEFGHIJK"[i]].width = x
    for row in w.iter_rows(min_row=2):
        for c in row:
            if w is not ws: c.border = BOX
            if c.column > 2 and (isinstance(c.value, int) or str(c.value).startswith("=")): c.number_format = "#,##0"
    w.page_setup.orientation = "landscape"; w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
ws.row_dimensions[4].height = 32; ws.freeze_panes = "C5"; w2.freeze_panes = w3.freeze_panes = "A2"
out = os.path.join(S.DESKTOP, f"피티솔루션_홈택스_위하고_비교_{day}.xlsx"); assert not os.path.exists(out), "이미 있음"
wb.save(out)
# 재검사: 엑셀로 다시 계산해 값 읽기
import axtax_common as cm, tempfile   # 엑셀이 다시 계산해 저장한 사본의 값을 읽음
with tempfile.TemporaryDirectory() as t:
    cp = os.path.join(t, "계산.xlsx"); cm.excel_batch([(out, cp, 51)])
    bk = openpyxl.load_workbook(cp, data_only=True); s = bk["비교"]
    bad = [i for i, a, b in chk if (s.cell(i, 7).value, s.cell(i, 10).value) != (-a, -b)]
    ps = sum(n(x["mn_mnam"]) for x in L if x["ty_mth"] == 2 and x["ty_mth2"] not in (57, 61)); tot = bk["매입 계정별"].cell(e + 1, 5).value == ps
    mm = sum(bk["차이 전표"].cell(i, 5).value for i in range(2, 2 + len(miss))) == sum(a for _, a, _ in chk)
    bk.close()
err = S.excel_errors(out)
print("비교", len(chk), "줄, 차이 전표", len(miss), "건, 카과·현과", c57, c61, "| 재검사: 차이칸 다름", bad, "수식 오류", err, "계정별 합계", tot, "차이 전표 합=차이", mm, "결산매출 같음", n(sales) == wsales); print(out)
