# -*- coding: utf-8 -*-
"""엑셀만: 국세 납부내역증명 ↔ 장부 대조 엑셀(두 회사). 이미 있으면 멈춤"""
import os, sys; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import *
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
OUT = "C:/Users/admin/Desktop/도화기술_피티솔루션 결산자료_20261224/도화기술_피티솔루션_국세납부_장부대조_20261224.xlsx"
assert not os.path.exists(OUT), "이미 있음"
wb = openpyxl.Workbook(); wb.remove(wb.active); th = Side(style="thin", color="BFBFBF"); BD = Border(th, th, th, th); Y = PatternFill("solid", fgColor="FFF2CC"); H = PatternFill("solid", fgColor="D9E1F2")
def sheet(name, title, head, rows, W, money=()):
    w = wb.create_sheet(name); w["A1"] = title; w["A1"].font = Font(bold=True, size=12); w.append(head); [w.append(r) for r in rows]
    for i, x in enumerate(W): w.column_dimensions[chr(65 + i)].width = x
    for r in w.iter_rows(min_row=2, max_col=len(head)):
        for c in r:
            c.border = BD; c.alignment = Alignment(wrap_text=True, vertical="center")
            if c.row == 2: c.font = Font(bold=True); c.fill = H
            elif c.column in money: c.number_format = "#,##0"
    w.freeze_panes = "A3"; w.page_setup.orientation = "landscape"; w.page_setup.paperSize = 9; w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    return w
R, E, V, chk = [], [], [], 0
for f in GL:
    pay, gl = read(f); used = set()
    for p in sorted(pay, key=lambda p: p["납부일"]):
        c = [g for g in gl if s(g["da_date"]) == p["납부일"] and s(g["cd_acctit"]) == "10300" and side(g) == "대" and amt(g) == p["합계"]]
        assert len(c) == 1, (f, p, len(c)); g = c[0]; used.add((g["da_date"], g["no_acct"])); chk += 1
        o = [x for x in slip(gl, g) if x is not g]
        d = p["납부일"]; r = len(R) + 3
        R.append([f, f"{d[:4]}-{d[4:6]}-{d[6:]}", p["귀속"], p["세목"], p["합계"], p["농특세"] or None, amt(g), f"=G{r}-E{r}", int(g["no_acct"]), " / ".join(f"{side(x)} {s(x['nm_acctit'])} {amt(x):,}" for x in o)])
    for g in gl:
        t = s(g["nm_remark"])
        if s(g["cd_acctit"]) == "10300" and (g["da_date"], g["no_acct"]) not in used and re.search(r"국세|국고환급|지방소|강남구|주민세|재산세|취득세|이천시지방|성남시지방|서울특지방", t) and "국세청" not in t:
            d = s(g["da_date"]); E.append([f, f"{d[:4]}-{d[4:6]}-{d[6:]}", "환급(입금)" if side(g) == "차" else "납부", t, amt(g), int(g["no_acct"]), " / ".join(f"{side(x)} {s(x['nm_acctit'])} {amt(x):,}" for x in slip(gl, g) if x is not g)])
    L = json.load(open(f"../피티솔루션_결산/다시읽기_{f}.json", encoding="utf-8"))["lines"]
    for q, a, b, pd in (("1분기", "01", "03", "20260424"), ("2분기", "04", "06", "20260724"), ("3분기", "07", "09", "20261026")):
        X = [x for x in L if x.get("ty_col") is None and a <= s(x["da_date"])[4:6] <= b]; tot = lambda ok: sum(n(x["mn_vat"]) for x in X if ok(int(x["ty_mth2"])))
        an = sum(amt(g) for g in gl if "공통 안분" in s(g["nm_remark"]) and side(g) == "차" and a <= s(g["da_date"])[4:6] <= b)
        r = len(V) + 3; V.append([f, q, tot(lambda t: t < 50), tot(lambda t: t in (51, 52, 55, 57, 61)), an or None, f"=C{r}-D{r}+E{r}", sum(p["합계"] for p in pay if p["납부일"] == pd), f"=F{r}-G{r}"])
assert chk == 26
C = [["두 회사", "국세 납부 26건(도화기술 13·피티솔루션 13)", "모두 장부에 같은 날짜·같은 금액으로 있음. 증명서에 없는 국세 납부가 장부에만 있는 것도 없음", "없음"],
 ["두 회사", "상반기 원천세 예수금", "1~6월에 뗀 소득세·지방소득세 = 연말정산 때 상계 + 7월 납부(차이 0)", "없음"],
 ["두 회사", "법인세등(998)", "2026년 장부의 법인세등은 모두 2025년분 납부·정리. 2026년분은 중간예납이 선납세금에 있음", "2026년분 법인세 추산을 넣을 때 선납세금과 정리"],
 ["피티솔루션", "11월 30일 종합부동산세", "세금과공과금으로 처리, 거래처 빈칸. 농어촌특별세 포함. 7월·9월에 제주 재산세를 같은 금액으로 냄 — 주택분으로 보임(짐작)", "어느 부동산분인지 확인 — 업무와 관련 없는 부동산이면 손금불산입. 사택이면 합산배제 대상이었는지도 확인"],
 ["피티솔루션", "4월 10일 근로소득세(2월 귀속)", "대표자 인정상여 소득세를 회사가 냄 — 잡손실. 지방소득세도 같은 날 잡손실", "손금불산입(회사가 대신 낸 소득세)"],
 ["피티솔루션", "1월 12일 근로소득세", "예수금보다 적게 내고 5자리 차이를 잡이익으로 처리 — 원 단위 버림보다 큼", "지난해 하반기 원천세 신고서와 예수금 차이의 원인 확인"],
 ["피티솔루션", "부가세 1~3분기", "지금 매입매출장으로 계산한 세액과 낸 세액이 분기마다 4자리 차이. 1·2분기는 서로 거의 상쇄, 3분기 차이는 부가세대급금에 남아 있음", "신고 뒤 바뀐 매입 줄로 보임(짐작). 신고분은 고치지 않고 2기 확정 때 대급금 잔액 확인"],
 ["도화기술", "부가세 1~3분기", "공통매입세액 안분(세금과공과금)을 더하면 납부액과 원 단위 버림만 차이", "없음"],
 ["두 회사", "지방세", "지방세는 이 증명서에 안 나옴. '지방세·환급' 시트에 장부 줄만 모아 둠", "위택스 지방세 세목별 과세증명서를 받으면 대조"],
 ["두 회사", "아직 안 낸 것", "7~12월 원천세(2027년 1월 납부)와 4분기 부가세는 증명서에 없는 것이 정상", "없음"]]
sheet("요약·확인할 것", "국세 납부내역증명(2026-12-24 발급, 수납 2026.01~12) ↔ 위하고 일반전표 대조 결과", ["회사", "항목", "본 것", "할 일"], C, [12, 34, 70, 60])
sheet("국세 납부 대조", "증명서 26건 ↔ 장부 보통예금 출금 (차이 = 장부 − 증명서)", ["회사", "납부일", "귀속", "세목", "증명서 금액", "그중 농특세", "장부 출금", "차이", "전표번호", "같은 전표의 다른 줄"], R, [12, 12, 10, 16, 15, 13, 15, 10, 9, 90], (5, 6, 7, 8))
sheet("부가세 계산", "분기별 매입매출장 세액 ↔ 낸 부가세 (차이 10원 미만 = 원 단위 버림)", ["회사", "분기", "매출세액", "매입세액(공제분)", "공통매입 안분(불공제)", "계산한 납부세액", "증명서 납부액", "차이"], V, [12, 9, 16, 18, 20, 18, 16, 12], (3, 4, 5, 6, 7, 8))
sheet("지방세·환급", "증명서에 안 나오는 세금 입출금 — 장부 줄만 모음(증명서 대조 아님)", ["회사", "날짜", "구분", "적요", "금액", "전표번호", "같은 전표의 다른 줄"], E, [12, 12, 12, 30, 15, 9, 100], (5,))
wb.save(OUT)
sys.path.insert(0, r"C:\hometax-axtax"); from axtax_common import excel_batch; import tempfile, shutil
t = os.path.join(tempfile.mkdtemp(), "x.xlsx"); excel_batch([(OUT, t, 51)]); z = openpyxl.load_workbook(t, data_only=True); shutil.copyfile(t, OUT)
q = list(z["국세 납부 대조"].iter_rows(min_row=3, values_only=True)); assert len(q) == 26 and all(r[7] == 0 for r in q)
for f in GL: assert sum(r[4] for r in q if r[0] == f) == sum(p["합계"] for p in read(f)[0])
print("26건 차이 0 · 부가세 차이", [(r[0], r[1], r[7]) for r in z["부가세 계산"].iter_rows(min_row=3, values_only=True)]); [print(r[:5]) for r in z["지방세·환급"].iter_rows(min_row=3, values_only=True)]
print("오류", [c.coordinate for w in z for r in w.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("#")])
