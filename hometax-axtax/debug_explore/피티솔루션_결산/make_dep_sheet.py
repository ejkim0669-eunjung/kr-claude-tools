# -*- coding: utf-8 -*-
"""피티솔루션 감가상각 9/30 전표(26~29번 18줄) → 12/31 연간분 입력표(엑셀만). 연 금액 = 결산자료입력 엑셀 '감가상각 안분'의 연 상각비(계산값).
시설장치 대변은 9/30 전표가 자산 계정(21900)으로 되어 있어 22000 감가상각누계액으로 바꿈(노란 칸). 인자: 재계산본 xlsx(form.py 임시폴더의 pt_calc.xlsx)"""
import sys, os, json, openpyxl
from openpyxl.styles import Font, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__)); n = lambda v: int(float(v or 0)); B = Font(bold=True); YEL = PatternFill("solid", fgColor="FFFF00")
gl = json.load(open(os.path.join(HERE, "gl_2026.json"), encoding="utf-8"))
old = [r for r in gl if r["da_date"] == 20260930 and str(r["no_acct"]) in ("26", "27", "28", "29")]
tb = {r["cd_acctit"]: r for r in json.load(open(os.path.join(HERE, "..", "결산준비", "자료", "피티솔루션", "tb_2026.json"), encoding="utf-8"))["main_rows"] if r.get("cd_acctit")}
print("시산표", [(k, tb[k]["nm_acctitpr"], tb[k].get("llp"), tb[k].get("rrp")) for k in ("21900", "22000") if k in tb])
assert tb["22000"]["nm_acctitpr"].strip() == "감가상각누계액" and n(tb["22000"]["rrp"]) == 37300794   # 전기말 누계 그대로
yr, m9 = {}, {}
for r in openpyxl.load_workbook(sys.argv[1], data_only=True)["감가상각 안분"].iter_rows(min_row=3, values_only=True):
    k = r[0][:-3] if r[0].endswith(" 소계") else r[1].strip() if r[0] == "차량운반구" else None
    if k and r[5]: yr[k], m9[k] = r[6], r[5]
yr["차량"], m9["차량"] = yr.pop("차량운반구"), m9.pop("차량운반구")
wb = openpyxl.Workbook(); a = wb.active; a.title = "입력표"
a.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요", "거래처코드", "거래처"])
c = wb.create_sheet("9월분 비교"); c.append(["9/30 전표", "구분", "계정코드", "계정과목", "거래처(자산명)", "9/30 입력액(9개월)", "12/31 연간액", "차이(10~12월)", "메모"])
for r in old:
    k = r["nm_trade"].strip(); v = n(r["mn_bungae1"]) or n(r["mn_bungae2"]); g = {"3": "차변", "4": "대변"}[str(r["ty_gubn"])]
    assert m9[k] == v, k
    cd, nm = r["cd_acctit"], r["nm_acctit"]; fix = cd == "21900"
    if fix: cd, nm = "22000", "감가상각누계액"
    a.append([int(r["no_acct"]) - 25, "2026-12-31", g, cd, nm, yr[k], r["nm_remark"].strip(), None, k])
    c.append([int(r["no_acct"]), g, r["cd_acctit"], r["nm_acctit"], k, v, yr[k], yr[k] - v, "12/31 은 22000 감가상각누계액으로 바꿈(9/30 은 시설장치 자산에서 직접 뺐음)" if fix else None])
    if fix:
        for q in (4, 5): a.cell(a.max_row, q).fill = YEL
        c.cell(c.max_row, 9).fill = YEL
for s in wb:
    for x in s[1]: x.font = B
    for k, w in zip("ABCDEFGHI", (10, 13, 11, 14, 26, 19, 24, 15, 60 if s is c else 28)): s.column_dimensions[k].width = w
    for row in s.iter_rows(min_row=2):
        for x in row:
            if isinstance(x.value, int) and x.value > 999: x.number_format = "#,##0"
    s.freeze_panes = "A2"
c.append([]); c.append(["9/30 전표 26~29번 18줄은 12/31 전표를 넣은 뒤 지웁니다. 연간액은 계산값(9개월분 × 12/9, 2026-03 취득분은 10/7)."])
out = os.path.join(os.path.expanduser("~"), "Desktop", "피티솔루션_감가상각_20261231_입력표.xlsx"); assert not os.path.exists(out), "이미 있음"
wb.save(out)
L = list(openpyxl.load_workbook(out)["입력표"].iter_rows(min_row=2, values_only=True))
for t in range(1, 5): assert sum(x[5] * (1 if x[2] == "차변" else -1) for x in L if x[0] == t) == 0, f"전표 {t} 차대"
print("저장", len(L), "줄 · 전표 4개 차대 같음 · 비용 합 = 안분 합", sum(x[5] for x in L if x[2] == "차변") == sum(yr[k] for k in ("건물", "구축물", "기계장치", "차량", "비품", "시설장치", "특허권")), out)
