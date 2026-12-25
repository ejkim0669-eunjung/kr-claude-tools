# -*- coding: utf-8 -*-
"""피티솔루션 1~12월 결산자료입력 엑셀(엑셀만, 위하고 안 씀). settlement_prep_axtax.py --firm 피티솔루션 --month 12 와 read_gl.py 뒤에 실행.
대장·전표 상각이 9월까지(월수 9, 9/30 전표)라 make_form 은 멈춤 → 자산별 연 상각비 = 9월까지 × 연 월수 ÷ 지금 월수(장부가액−1,000 넘지 않게), 10~12월분만 더함(노란 칸).
상각 경비구분은 9/30 전표대로: 기계장치 = 공사원가(618), 나머지 판관(818), 특허권 840. 인자: 임시폴더(재계산용)"""
import sys, os, json, datetime
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, axtax_common as cm
from openpyxl.styles import Font, PatternFill, Alignment
D = r"C:\hometax-axtax\debug_explore\결산준비\자료\피티솔루션" + "\\"
J = lambda f: json.load(open(D + f, encoding="utf-8")); n = lambda v: int(float(v or 0))
OUT = r"C:\Users\admin\Desktop\2026년 귀속 결산\피티,도화구조,도화기술\피티솔루션 12월 귀속 결산자료입력_" + f"{datetime.date.today():%Y%m%d}.xlsx"
YEL, ORA, B = PatternFill("solid", fgColor="FFFF00"), PatternFill("solid", fgColor="FCE4D6"), Font(bold=True)
NUM, PCT = "#,##0;[Red]-#,##0", "0.00%;[Red]-0.00%"
grid, pl, mfg = J("grid_확인_12.json"), J("pl_2025.json")[0]["body"], J("mfg_2025.json")[0]["body"]
fa = [r for r in J("fa_2026.json")["rows"] if r.get("cd_acctit")]
gl = json.load(open(r"C:\hometax-axtax\debug_explore\피티솔루션_결산\gl_2026.json", encoding="utf-8"))
R = {}
for i, g in enumerate(grid): R.setdefault(g["nm_item"].strip(), 3 + i)
val = lambda k: grid[R[k] - 3].get("p2") or 0
def head(ws, r=2):
    for c in ws[r]: c.font = B; c.alignment = Alignment(horizontal="center")

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
# 감가상각 안분
a = wb.create_sheet("감가상각 안분")
a.append(["고정자산관리대장(9월까지 계산됨) → 12월까지. 연 상각비 = 9월까지 × 연 월수 ÷ 대장 월수, 장부가액에서 1,000원은 남김. 계산값이니 대장을 12월로 다시 계산한 뒤 맞춰 볼 것"]); a["A1"].font = B
a.append(["계정", "자산명", "취득일", "대장 월수", "연 월수", "9월까지(전표에 있음)", "연 상각비(계산)", "10~12월 추가", "장부 구분", "대장 구분"]); head(a)
SUB, book = {}, {}
for k in dict.fromkeys(r["nm_acctit"].strip() for r in fa):
    s0 = a.max_row + 1
    for r in [x for x in fa if x["nm_acctit"].strip() == k]:
        d, m, v = str(r["da_acquire"]), n(r["cnt_conts"]), n(r["mn_codepre"])
        full = 12 if d[:4] < "2026" else 13 - int(d[4:6])
        assert not r.get("da_trananddisuse") and full - m == 3, r["nm_fixast"]
        left = n(r["mn_base"]) + n(r["mn_new"]) - (0 if k == "특허권" else n(r["mn_ftdepsum"]))   # 특허권(직접상각) 기초가액 = 이미 장부가액
        yr = max(v, min(round(v * full / m), left - 1000)) if v else 0
        a.append([k, r["nm_fixast"], f"{d[:4]}-{d[4:6]}-{d[6:]}", m, full, v, yr, None, "공사원가" if k == "기계장치" else "판관비", r["ty_cost"]])
        q = a.max_row; a.cell(q, 8, f"=G{q}-F{q}"); book[k] = book.get(k, 0) + v
    q = a.max_row; a.append([k + " 소계", None, None, None, None] + [f"=SUM({c}{s0}:{c}{q})" for c in "FGH"]); SUB[k] = q + 1
    for c in a[q + 1]: c.font = B
for row in a.iter_rows(min_row=3, min_col=6, max_col=8):
    for c in row: c.number_format = NUM
for c, w in zip("ABCDEFGHIJ", (16, 46, 12, 9, 9, 20, 18, 16, 11, 11)): a.column_dimensions[c].width = w
a.freeze_panes = "C3"
# 9/30 전표 = 대장
dep = {c: sum(n(r["mn_bungae1"]) - n(r["mn_bungae2"]) for r in gl if str(r["cd_acctit"]) == c and r["da_date"]) for c in ("61800", "81800", "84000")}
SG = [k for k in book if k not in ("기계장치", "특허권")]
assert dep == {"61800": book["기계장치"], "81800": sum(book[k] for k in SG), "84000": book["특허권"]}, "대장 ≠ 9/30 전표"
hm, hs, hi = R["(2). 일반감가상각비"], R["4). 감가상각비"], R["6). 무형고정자산상각"]
assert (val("(2). 일반감가상각비"), val("4). 감가상각비"), val("6). 무형고정자산상각")) == tuple(dep.values())
X = {"m": f"'감가상각 안분'!H{SUB['기계장치']}", "s": "+".join(f"'감가상각 안분'!H{SUB[k]}" for k in SG), "i": f"'감가상각 안분'!H{SUB['특허권']}"}
# Sheet1
ws["A1"] = f"(주)피티솔루션 2026.12.31 (위하고 {datetime.date.today():%Y.%m.%d} 조회)"; ws["A1"].font = Font(bold=True, size=12)
ws["F1"] = "노란 칸 = 위하고 값 + 감가상각 10~12월분(계산값, 아직 전표 없음). 나머지는 위하고 결산자료입력 그대로"
for c, v in enumerate(["과목", "결산분개", "결산정리사항", "결산금액(합계)", "메모"], 1): ws.cell(2, c, v)
head(ws)
for i, g in enumerate(grid):
    ws.cell(3 + i, 1, g["nm_item"])
    for c, k in ((2, "p0"), (3, "p1"), (4, "p2")): ws.cell(3 + i, c, g.get(k) or None).number_format = NUM
for r, k, t in ((hm, "m", "기계장치 — 9/30 전표 + 10~12월분"), (hs, "s", "9/30 전표 + 10~12월분"), (hi, "i", "특허권 — 9/30 전표 + 10~12월분")):
    ws.cell(r, 2).value = f"={grid[r-3]['p0']}+{X[k]}"; ws.cell(r, 4).value = f"=B{r}"; ws.cell(r, 2).fill = ws.cell(r, 4).fill = YEL; ws.cell(r, 5, t)
PM, PS = f"(D{hm}-{dep['61800']})", f"(D{hs}-{dep['81800']}+D{hi}-{dep['84000']})"
for k, t in [(k, f"+{PM}") for k in ("7)경  비", "10)당기 총공사원가", "11)당기공사원가", "도급공사매출원가", "2. 매출원가")] + [("3. 매출총이익", f"-{PM}"), ("4. 판매비와 일반관리비", f"+{PS}"), ("5. 영업이익", f"-{PM}-{PS}"), ("8. 법인세차감전이익", f"-{PM}-{PS}")]:
    c = ws.cell(R[k], 4); c.value = f"={val(k)}{t}"; c.fill = YEL
P = {x["nm_acctit"].strip(): x for x in pl}; M = {x["nm_pname"].strip(): n(x["before_p"]) or n(x["before_sum"]) for x in mfg}
v25 = lambda x: n(x["mn_btotal1"]) or n(x["mn_btotal2"]); v26 = lambda x: n(x["mn_total1"]) or n(x["mn_total2"])
top, s25 = R["1. 매출액"], v25(P["Ⅰ. 매출액"])
for k, k25, nm in (("5. 영업이익", "Ⅴ. 영업이익", "영업이익율"), ("8. 법인세차감전이익", "Ⅷ. 법인세차감전이익", "세전이익율")):
    r = R[k]; assert abs(v25(P[k25]) / s25 * 100 - float(P[k25]["percent2"])) < .01
    for q, t, f in ((r, f"2026년 {nm}", f"=D{r}/D{top}"), (r + 1, f"2025년 {nm}", f"={v25(P[k25])}/{s25}")):
        ws.cell(q, 6, t).font = B; ws.cell(q, 7, f).number_format = "0.00%"; ws.cell(q, 7).fill = YEL
    ws.cell(r + 1, 8, "위하고 손익계산서 전기(2025년 1~12월) ÷ 매출액")
for c, w in zip("ABCDEFG", (38, 18, 18, 18, 34, 20, 12)): ws.column_dimensions[c].width = w
ws.freeze_panes = "B3"
# 2025 비교
c = wb.create_sheet("2025 비교", 1)
c.append(["(주)피티솔루션 손익 비교 — 2026년 1~12월(감가상각 12월까지) ↔ 2025년 1~12월(위하고 손익계산서·공사원가명세서 전기). 매출대비 차이 5%p 이상 주황"]); c["A1"].font = B
c.append(["과목", "2026년", "2025년", "차이", "2026 매출대비", "2025 매출대비", "비율 차이(%p)"]); head(c)
S = lambda k: f"=Sheet1!D{R[k]}"
LINK = {"Ⅱ. 매출원가": "2. 매출원가", "도급공사매출원가": "도급공사매출원가", "Ⅲ. 매출총이익": "3. 매출총이익", "Ⅳ. 판매비와 관리비": "4. 판매비와 일반관리비",
        "감가상각비": "4). 감가상각비", "무형고정자산상각": "6). 무형고정자산상각", "Ⅴ. 영업이익": "5. 영업이익", "Ⅷ. 법인세차감전이익": "8. 법인세차감전이익"}
cg = {g["nm_item"].strip(): (R["2. 매출원가"] + i, g) for i, g in enumerate(grid[R["2. 매출원가"] - 3:R["3. 매출총이익"] - 3])}
CL = {"당기 원재료(도급)매입액": "(2). 당기 원재료(도급) 매입액", "Ⅰ. 공사원재료비": "1)원재료비", "Ⅱ. 노무비": "3)노 무 비", "임금": "(1). 임금", "퇴직급여": "(2). 퇴직급여", "Ⅳ. 경비": "7)경  비", "감가상각비": "(2). 일반감가상각비", "Ⅴ. 당기총공사비용": "10)당기 총공사원가", "Ⅹ. 합계": "10)당기 총공사원가", "ⅩⅢ. 당기공사원가": "11)당기공사원가"}
rows, used = [], set()
for x in pl:
    k = x["nm_acctit"].strip()
    rows.append((x["nm_acctit"], f"=Sheet1!D{R['8. 법인세차감전이익']}-{v26(P['Ⅸ. 법인세등'])}" if k.startswith("Ⅹ") else S(LINK[k]) if k in LINK else v26(x), v25(x)))
rows.append(("[공사원가 내역]", None, None))
for k, v in M.items():
    t = CL.get(k, k)
    if t in cg:
        r, g = cg[t]; used.add(t); rows.append(("    " + k if k[0] not in "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ" else k, f"=Sheet1!{'D' if g.get('p2') else 'C'}{r}", v))
    elif v: rows.append(("    " + k, 0, v))
HD = {"2. 매출원가", "도급공사매출원가", "원재료비", "(2). 당기 원재료(도급) 매입액", "(1). 복리후생비 외"}
miss = [t for t, (r, g) in cg.items() if (g.get("p0") or g.get("p1") or g.get("p2")) and t not in used | HD]; assert not miss, miss
for i, (nm, x, y) in enumerate(rows):
    r = 3 + i; c.append([nm, x, y] + ([f"=B{r}-C{r}", f"=B{r}/B$3", f"=C{r}/C$3", f"=E{r}-F{r}"] if y is not None else []))
    for q in range(2, 8): c.cell(r, q).number_format = NUM if q < 5 else PCT
    if nm.strip()[0] in "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ[": c.cell(r, 1).font = B
from openpyxl.formatting.rule import FormulaRule
c.conditional_formatting.add(f"G3:G{2+len(rows)}", FormulaRule(formula=["AND(ISNUMBER(G3),ABS(G3)>=0.05)"], fill=ORA))
c.column_dimensions["A"].width = 32; c.freeze_panes = "B3"
for k in "BCDEFG": c.column_dimensions[k].width = 17
w = wb.create_sheet("확인할 것", 2)
for row in [["결산 확정 전에 확인할 것 (2026-12-24 기준)"], ["항목", "내용"],
    ["퇴직급여", "2025년에는 크게 있었는데(퇴직연금 납입으로 보임, 짐작) 2026년은 적음 — 12월 말까지 퇴직연금 납입·추계액 확인. 2025년 한도초과액 유보 추인도 같이"],
    ["퇴직연금운용수익", "2025년에는 있었는데 2026년은 0 — 12월 31일 적립금 확인서로 계상할지"],
    ["매출", "2025년보다 크게 줄었음 — 12월 말까지 발행할 공사 매출이 남았는지, 기말 미완성공사가 있는지(지금 0)"],
    ["설계용역비·외주공사비", "공사원가의 설계용역비가 2025년보다 아주 많이 줄었고 외주공사비도 줄었음 — 받을 계산서가 남았는지"],
    ["투자자산처분이익", "6월 펀드 해지 이익이 영업외수익 대부분 — 원천징수세액(선납세금) 대조"],
    ["12월 비용", "현장 임금(604)이 12월에는 0, 카드·세금계산서도 12월분이 덜 들어옴 — 다 들어온 뒤 다시 뽑기"],
    ["감가상각", "장부는 9월 30일까지만 있음. 10~12월분은 이 엑셀의 계산값 — 대장을 12월로 다시 계산하고 전표를 넣어야 함"],
    ["기계장치 구분", "유압전동펌프(2024-12 취득)는 대장이 800번대(판관)인데 전표는 공사원가 — 전표대로 두었음, 어느 쪽인지 확인"],
    ["공사원가 지급임차료", "마이너스로 되어 있음 — 계정이 바뀌었거나 취소 전표만 남은 것인지 확인"],
    ["대손충당금", "1월 1일에 전액 환입만 되어 있음 — 12월 말 공사미수금 기준으로 다시 설정할지"],
    ["기업업무추진비", "한도 계산값(중소기업 가정)보다 많음 — 한도초과액 손금불산입 예상"],
    ["법인세등", "3~6월에 낸 금액만 있음. 2026년분 법인세 추산은 아직 안 넣음"],
    ["홈택스 대조", "피티솔루션은 세금계산서·카드 홈택스 비교를 아직 안 했음"]]: w.append(row)
w["A1"].font = B; head(w); w.column_dimensions["A"].width = 22; w.column_dimensions["B"].width = 110
wb.move_sheet("감가상각 안분", 3); wb.save(OUT)
rec = J("last_out.json"); rec["form"] = OUT; json.dump(rec, open(D + "last_out.json", "w", encoding="utf-8"), ensure_ascii=False)
if "adj" in rec:   # 준비상황 퇴직급여 칸 = 이 회사 계정(808·609)
    aw = openpyxl.load_workbook(rec["adj"]); s = aw["준비상황"]; h = [r for r in range(4, s.max_row + 1) if s.cell(r, 2).value == "퇴직급여"]; assert len(h) == 1
    s.cell(h[0], 5).value = "808·609 퇴직급여 비용"; s.cell(h[0], 6).value = v26(P["퇴직급여"]) + (cg["(2). 퇴직급여"][1]["p1"] or 0); aw.save(rec["adj"])
# 재검사: 엑셀로 다시 계산한 값
os.makedirs(sys.argv[1], exist_ok=True); T = os.path.join(os.path.normpath(sys.argv[1]), "pt_calc.xlsx"); cm.excel_batch([(OUT, T, 51)])
z = openpyxl.load_workbook(T, data_only=True); q = z["Sheet1"]; g = lambda k: q.cell(R[k], 4).value or 0
err = [f"{s.title}!{c.coordinate}" for s in z for row in s.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
ch = [c for i, x in enumerate(grid) for c, k in ((2, "p0"), (3, "p1"), (4, "p2")) if (q.cell(3 + i, c).value or 0) != (x.get(k) or 0) and wb["Sheet1"].cell(3 + i, c).fill != YEL]
add = sum(z["감가상각 안분"].cell(SUB[k], 8).value for k in SUB)
print("[재검사] 노란 칸 밖 위하고와 다른 칸", len(ch), "· 수식 오류", err or 0)
print("  매출-원가-판관=영업", g("1. 매출액") - g("2. 매출원가") - g("4. 판매비와 일반관리비") == g("5. 영업이익"), "· 영업+외수-외비=세전", g("5. 영업이익") + g("6. 영업외 수익") - g("7. 영업외 비용") == g("8. 법인세차감전이익"),
      "· 위하고 세전 − 추가 상각 = 세전", val("8. 법인세차감전이익") - add == g("8. 법인세차감전이익"))
zc = {str(r[0]).strip(): r for r in list(z["2025 비교"].iter_rows(min_row=3, values_only=True))[:len(pl)]}; zr = list(z["2025 비교"].iter_rows(min_row=3, values_only=True)); names = [str(r[0]).strip() for r in zr]
for j in (1, 2):
    i4, i5, i6, i7 = (names.index(k) for k in ("Ⅳ. 판매비와 관리비", "Ⅴ. 영업이익", "Ⅵ. 영업외수익", "Ⅶ. 영업외비용")); cs = zr[len(pl) + 1:]
    print("  판관 내역 합", sum(r[j] or 0 for r in zr[i4 + 1:i5]) == zr[i4][j], "· 영업외 합", sum(r[j] or 0 for r in zr[i6 + 1:i7]) == zr[i6][j], "· 원가 재료+노무+경비", sum(r[j] or 0 for r in cs if str(r[0]).startswith(("Ⅰ.", "Ⅱ.", "Ⅳ."))) == zc["Ⅱ. 매출원가"][j],
          "· 경비 내역", sum(r[j] or 0 for r in cs[[str(r[0]) for r in cs].index("Ⅳ. 경비") + 1:[str(r[0]) for r in cs].index("Ⅴ. 당기총공사비용")]) == [r for r in cs if r[0] == "Ⅳ. 경비"][0][j])
for r in q.iter_rows(min_col=6, max_col=7, min_row=3, values_only=True):
    if r[0]: print("  ", r[0], f"{r[1]:.4%}")
print("  5%p 이상:", [n_ for n_, r in zip(names, zr) if r[6] is not None and abs(r[6]) >= .05]); print("저장:", OUT)
