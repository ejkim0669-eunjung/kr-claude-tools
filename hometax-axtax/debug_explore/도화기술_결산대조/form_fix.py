# -*- coding: utf-8 -*-
"""settlement_prep_axtax.py --firm 도화기술 뒤에 실행(엑셀만, 위하고 안 씀).
감가상각이 위하고에 이미 전표로 있어 make_form 이 자산별 금액을 한 번 더 더함 → 위하고 값으로 되돌리고, 2025 이익율·과목별 비교·확인할 것 시트를 넣음.
준비상황 엑셀은 퇴직급여 칸(808)을 채움. 자료 = 결산준비\\자료\\도화기술\\"""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, re, subprocess
from openpyxl.styles import Font, PatternFill, Alignment
def excel_errors(path):   # settlement_check 것과 같음 + 한글 시트 이름 출력 읽기(cp949, 그쪽은 None 으로 죽음)
    import subprocess, re as _re
    ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8;$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{path}',0,$true);$x.CalculateFull();$o=@();"
          "foreach($s in $w.Worksheets){foreach($c in $s.UsedRange.Cells){if($c.HasFormula -and $c.Text -like '#*'){$o+=$s.Name+'!'+$c.Address(0,0)}}};"
          "$w.Close($false);'ERR:'+($o -join ',')}finally{$x.Quit()}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, encoding="utf-8", errors="replace", timeout=180)
    m = _re.search(r"ERR:(.*)", r.stdout or "")
    if not m: raise SystemExit(f"엑셀 재계산 검사 실패: {(r.stderr or '').strip()[:200]}")
    return [x for x in m.group(1).strip().split(",") if x]
D = r"C:\hometax-axtax\debug_explore\결산준비\자료\도화기술" + "\\"
J = lambda f: json.load(open(D + f, encoding="utf-8"))
YEL, ORA, B = PatternFill("solid", fgColor="FFFF00"), PatternFill("solid", fgColor="FCE4D6"), Font(bold=True)
last, grid, pl = J("last_out.json"), J("grid_확인_12.json"), J("pl_2025.json")[0]["body"]
f = last["form"]; wb = openpyxl.load_workbook(f); ws = wb["Sheet1"]
R = {}
for i, g in enumerate(grid):
    r = 3 + i; R.setdefault(g["nm_item"].strip(), r)
    assert ws.cell(r, 1).value == g["nm_item"]
    for c, k in ((2, "p0"), (3, "p1"), (4, "p2")):
        ws.cell(r, c).value = g.get(k) or None; ws.cell(r, c).number_format = "#,##0"; ws.cell(r, c).fill = PatternFill()
v = lambda n: grid[R[n] - 3]["p2"] or 0
assert v("5. 영업이익") == v("3. 매출총이익") - v("4. 판매비와 일반관리비") and v("8. 법인세차감전이익") == v("5. 영업이익") + v("6. 영업외 수익") - v("7. 영업외 비용")
ws["F1"] = "금액 = 위하고 결산자료입력 그대로. 감가상각비는 2026-12-31 전표로 이미 들어 있음(자산별 내역 = '감가상각 안분' 시트)"
ws.cell(R["4). 감가상각비"], 5).value = "차량운반구 + 비품 + 소프트웨어 − 소프트웨어 국고보조금 상계"
ws.cell(R["6). 무형고정자산상각"], 5).value = "특허권"
top, op, tx = R["1. 매출액"], R["5. 영업이익"], R["8. 법인세차감전이익"]
ws.cell(tx, 5).value = "위하고 결산금액"
P = {x["nm_acctit"].strip(): x for x in pl}; n2 = lambda x, k: int((x[f"mn_{k}1"] or 0) or (x[f"mn_{k}2"] or 0))
T = {"5. 영업이익": "Ⅴ. 영업이익", "8. 법인세차감전이익": "Ⅷ. 법인세차감전이익"}
s25 = n2(P["Ⅰ. 매출액"], "btotal")
for n, k in T.items():
    r = R[n]; nm = "영업이익율" if n[0] == "5" else "세전이익율"; v25 = n2(P[k], "btotal")
    assert abs(v25 / s25 * 100 - float(P[k]["percent2"])) < .01 and n2(P[k], "total") == v(n)
    for q, lab, val in ((r, f"2026년 {nm}", f"=D{r}/D{top}"), (r + 1, f"2025년 {nm}", f"={v25}/{s25}")):
        ws.cell(q, 6, lab).font = B; ws.cell(q, 7, val).number_format = "0.00%"; ws.cell(q, 7).fill = YEL; ws.cell(q, 8).value = None
    ws.cell(r + 1, 8, "위하고 손익계산서 전기(2025년 1~12월) ÷ 매출액")
for n in ("2025 비교", "확인할 것"):
    if n in wb.sheetnames: del wb[n]
c = wb.create_sheet("2025 비교", 1)
c.append(["주식회사 도화기술 손익 비교 — 위하고 손익계산서 당기(2026년 1~12월) ↔ 전기(2025년 1~12월). 매출대비 차이 5%p 이상 주황"]); c["A1"].font = B
c.append(["과목", "2026년", "2025년", "차이", "2026 매출대비", "2025 매출대비", "비율 차이(%p)"])
for x in c[2]: x.font = B; x.alignment = Alignment(horizontal="center")
S = "$3"
for i, x in enumerate(pl):
    r = 3 + i; a, b = n2(x, "total"), n2(x, "btotal")
    c.append([x["nm_acctit"], a, b, f"=B{r}-C{r}", f"=B{r}/B{S}", f"=C{r}/C{S}", f"=E{r}-F{r}"])
    for k in (2, 3, 4): c.cell(r, k).number_format = "#,##0;[Red]-#,##0"
    for k in (5, 6, 7): c.cell(r, k).number_format = "0.00%;[Red]-0.00%"
    if x["nm_acctit"].strip()[0] in "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ": c.cell(r, 1).font = B
    if abs(a / n2(pl[0], "total") - b / s25) >= .05: c.cell(r, 7).fill = ORA
c.column_dimensions["A"].width = 32; c.freeze_panes = "B3"
for k in "BCDEFG": c.column_dimensions[k].width = 16
w = wb.create_sheet("확인할 것", 2)
for row in [["결산 확정 전에 확인할 것 (2026-12-24 기준)"], ["항목", "내용"],
    ["상여금", "2025년에는 있었는데 2026년은 0 — 지급했거나 연말에 줄 것이 있는지"],
    ["외주용역비", "2025년보다 크게 줄었음 — 12월까지 받을 계산서가 더 있는지"],
    ["12월 카드", "11월 27일 뒤 카드 사용분 아직 없음 — 홈택스에 2027-01-13쯤 올라오면 수집·전송 뒤 다시"],
    ["12월 세금계산서", "3건이 위하고에만 있음(홈택스 반영 전으로 보임, 짐작). 12월 말까지 추가 발행분도 확인"],
    ["카드 공제 구분", "홈택스와 공제·불공 구분이 다른 273건 — '도화기술_홈택스_위하고_비교' 엑셀 참고"],
    ["법인세등", "3·4월에 낸 금액만 있음. 2026년분 법인세 추산은 아직 안 넣음(세전이익까지는 영향 없음)"],
    ["외화·평가", "매도가능증권(출자금) 평가 — 2025년처럼 12월 31일 출자확인서로 평가할지"]]: w.append(row)
w["A1"].font = B
for x in w[2]: x.font = B
w["A9"] = "출자금 평가"
w.column_dimensions["A"].width = 20; w.column_dimensions["B"].width = 95
wb.save(f)
if "adj" in last:   # 준비상황: 퇴직급여는 808 계정
    aw = openpyxl.load_workbook(last["adj"]); a = aw["준비상황"]; hit = [r for r in range(4, a.max_row + 1) if a.cell(r, 2).value == "퇴직급여"]
    assert len(hit) == 1; a.cell(hit[0], 5).value = "808 퇴직급여 비용"; a.cell(hit[0], 6).value = n2(P["퇴직급여"], "total")
    a["A2"] = a["A2"].value.replace("누계", "누계(12/31 전표 제외)", 1) if "12/31" not in a["A2"].value else a["A2"].value
    aw.save(last["adj"])
# 재검사: 저장본 = 위하고, 상각 = 대장 합 − 국고보조금
ws = openpyxl.load_workbook(f)["Sheet1"]
bad = [g["nm_item"] for i, g in enumerate(grid) for q, k in ((2, "p0"), (3, "p1"), (4, "p2")) if (ws.cell(3 + i, q).value or 0) != (g.get(k) or 0)]
fa = sum(int(float(r["mn_codepre"] or 0)) for r in J("fa_2026.json")["rows"] if r.get("cd_acctit"))
dep = grid[R["4). 감가상각비"] - 3]["p2"] + grid[R["6). 무형고정자산상각"] - 3]["p2"]
print("[재검사] 위하고와 다른 칸", bad or 0, "· 대장 연 상각비 − 장부 상각비 =", fa - dep, "(국고보조금 상계 96000 이어야)", fa - dep == 96000)
for q in [f] + ([last["adj"]] if "adj" in last else []): print("[엑셀 오류]", os.path.basename(q), excel_errors(q) or "없음")
print("저장:", f)
