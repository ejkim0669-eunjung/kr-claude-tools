# -*- coding: utf-8 -*-
"""도화기술 2026 감가상각 12/31 연간분 입력표(엑셀만). 금액 = 고정자산관리대장 회사계상상각비 합, 국고보조금 상계 = 9/30 금액 ×12/9(=2025-12-31 금액)."""
import os, json, openpyxl
from openpyxl.styles import Font
HERE = os.path.dirname(os.path.abspath(__file__))
n = lambda v: int(float(str(v or 0).replace(",", "")))
J = lambda f: json.load(open(os.path.join(HERE, f), encoding="utf-8"))
fa = [r for r in J("fa_2026.json")["rows"] if (r.get("nm_fixast") or "").strip() and r.get("cd_acctit")]
yr = lambda a: sum(n(r["mn_codepre"]) for r in fa if int(r["cd_acctit"]) == a)
old = [r for r in J("gl_2026.json") if str(r["da_date"]) == "20260930" and r["no_acct"] == "9"]
amt = lambda r: n(r["mn_bungae1"]) or n(r["mn_bungae2"])
sub = amt(old[-1]) * 4 // 3
p25 = [amt(r) for r in json.load(open(os.path.join(HERE, "..", "도화기술_투자금", "일반전표_2025.json"), encoding="utf-8")) if r["cd_acctit"] == "22300"]
assert len(old) == 10 and p25 == [sub], "국고보조금 연간액이 작년과 다름"
new = [yr(232)] * 2 + [yr(208)] * 2 + [yr(212)] * 2 + [yr(221)] * 2 + [sub] * 2
R = "당기말 감가상각비계상"
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요"])
cmp_ = wb.create_sheet("9월분 비교"); cmp_.append(["구분", "계정코드", "계정과목", "9/30 입력액(9개월)", "12/31 연간액", "차이(3개월)", "9/30 적요"])
for r, a in zip(old, new):
    g = {"3": "차변", "4": "대변"}[str(r["ty_gubn"])]; t = r["nm_remark"].strip()
    ws.append([1, "2026-12-31", g, r["cd_acctit"], r["nm_acctit"], a, R if t.startswith("비품매각") else t])
    cmp_.append([g, r["cd_acctit"], r["nm_acctit"], amt(r), a, a - amt(r), t])
for s in wb:
    for c in s[1]: c.font = Font(bold=True)
    for c, w in zip("ABCDEFG", (8, 13, 24, 20, 22, 18, 44)): s.column_dimensions[c].width = w
    for row in s.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, int) and c.value > 999: c.number_format = "#,##0"
out = os.path.join(os.path.expanduser("~"), "Desktop", "도화기술_감가상각_20261231_입력표.xlsx")
assert not os.path.exists(out), "이미 있음"
wb.save(out)
L = [r for r in openpyxl.load_workbook(out)["입력표"].iter_rows(min_row=2, values_only=True)]
assert len(L) == 10 and sum(x[5] for x in L if x[2] == "차변") == sum(x[5] for x in L if x[2] == "대변")
print("저장·재검사 통과, 10줄 차대 같음 →", out)
