# 미지급금(25300) 2024~2026 계정별원장 → 거래처별 잔액(대변-차변), 음수(차변 잔액) 거래처 줄 내역 엑셀 — 읽기만, 2026-12-11
import json, os, sys, openpyxl
from openpyxl.styles import Font, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = r"C:\Users\admin\Desktop\케이엔태경이엔씨_미지급금_거래처별_20261211.xlsx"
TB_2026 = -378705173   # 시산표 2026.12.11 미지급금 대변 잔액(화면)
n = lambda v: int(float(v or 0))
lines, ends = [], {}
for y in (2024, 2025, 2026):
    L = json.load(open(os.path.join(HERE, f"원장_253_{y}.json"), encoding="utf-8"))
    L = L if isinstance(L, list) else next(v for v in L.values() if isinstance(v, list))
    op = [n(r.get("mn_bungae_dae")) - n(r.get("mn_bungae_cha")) for r in L if "이월" in str(r.get("nm_remark"))]
    ln = [r for r in L if r.get("da_date") and str(r.get("cd_acctit")) == "25300"]
    if y > 2024:
        assert op == [ends[y - 1]], f"{y} 이월 {op} ≠ {y-1} 기말 {ends[y-1]}"
    ends[y] = (op[0] if op else 0) + sum(n(r.get("mn_bungae_dae")) - n(r.get("mn_bungae_cha")) for r in ln)
    for r in ln:
        lines.append((y, r))
assert ends[2026] == TB_2026, f"2026 기말 {ends[2026]} ≠ 시산표 {TB_2026}"
bal, info = {}, {}
for y, r in lines:
    k = str(r.get("cd_trade") or "")
    bal[k] = bal.get(k, 0) + n(r.get("mn_bungae_dae")) - n(r.get("mn_bungae_cha"))
    info.setdefault(k, {"name": r.get("nm_trade") or "(거래처 없음)", "n": 0, "last": ""})
    info[k]["n"] += 1; info[k]["last"] = f"{y}-{r['da_date']}"
assert sum(bal.values()) == ends[2026]
neg = sorted([k for k in bal if bal[k] < 0], key=lambda k: bal[k])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "거래처별 잔액"
ws.append(["거래처코드", "거래처", "잔액(대변-차변, 음수=차변 남음)", "줄 수", "마지막 일자", "표시"])
for k in sorted(bal, key=lambda k: bal[k]):
    ws.append([k, info[k]["name"], bal[k], info[k]["n"], info[k]["last"], "음수" if bal[k] < 0 else ""])
    if bal[k] < 0:
        for c in ws[ws.max_row]: c.fill = PatternFill("solid", fgColor="F8CBAD")
ws.append([]); ws.append(["", "합계", sum(bal.values())]); ws.append(["", "시산표 2026.12.11", TB_2026])
for r in ws.iter_rows(min_row=2):
    if isinstance(r[2].value, int): r[2].number_format = "#,##0"
d = wb.create_sheet("음수 거래처 줄")
d.append(["거래처", "연도", "일자", "전표번호", "적요", "차변", "대변", "누계(대-차)"])
for k in neg:
    run = 0
    for y, r in lines:
        if str(r.get("cd_trade") or "") != k: continue
        run += n(r.get("mn_bungae_dae")) - n(r.get("mn_bungae_cha"))
        d.append([info[k]["name"], y, r["da_date"], r.get("no_acct"), r.get("nm_remark"), n(r.get("mn_bungae_cha")), n(r.get("mn_bungae_dae")), run])
    d.append([])
for r in d.iter_rows(min_row=2):
    for c in r[5:8]:
        if isinstance(c.value, int): c.number_format = "#,##0"
for s, ws_ in ((ws, (12, 30, 22, 8, 12, 6)), (d, (26, 6, 8, 9, 40, 14, 14, 14))):
    for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9")
    for i, w in enumerate(ws_): s.column_dimensions["ABCDEFGH"[i]].width = w
    s.freeze_panes = "A2"
wb.save(OUT)
chk = list(openpyxl.load_workbook(OUT)["거래처별 잔액"].iter_rows(min_row=2, values_only=True))
assert [r[2] for r in chk if r and r[1] == "합계"] == [TB_2026]
dd = lambda v: f"{'-' if v < 0 else ''}{len(str(abs(v)))}자리"
print("이월 연결 맞음, 2026 기말 = 시산표. 거래처", len(bal), "곳, 음수", len(neg), "곳")
for k in neg[:25]:
    print(f"  {info[k]['name']} | {dd(bal[k])} | 줄 {info[k]['n']} | 마지막 {info[k]['last']}")
print("음수 합", dd(sum(bal[k] for k in neg)), "/ 양수 합", dd(sum(v for v in bal.values() if v > 0)))
