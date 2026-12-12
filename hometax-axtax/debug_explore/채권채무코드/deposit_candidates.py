# 미수금(12000) 중 임대보증금으로 짐작되는 줄 후보 (2026-12-08, 읽기만) — 100만↑·10만 단위. 바탕화면 엑셀 + 재검사
import sys, os, json, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
import move_inout_sheet as MS
sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "한국대학봉사회_미수금중_보증금후보_2026.xlsx")
D = json.load(open(MS.GL, encoding="utf-8")); S = json.load(open(MS.SLIPS, encoding="utf-8"))
rows, last, _ = MS.build(S, [r for r in D if not r["cd_acctit"].startswith("120")])
state = {r["거래처코드"]: r["상태"] for r in rows}
a = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
sale = collections.defaultdict(set)
for s in S:
    if str(s["ty_mth"]) == "1": sale[MS.c10(s["cd_trade"])].add(int(s.get("mn_sum") or 0))
deps = collections.Counter(a(r) for r in D if r["cd_acctit"] == "29400")
C = [r for r in D if r["cd_acctit"].startswith("120") and a(r) >= 1000000 and a(r) % 100000 == 0]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "보증금후보"
ws.append(["날짜", "전표", "구분(3출금·4입금)", "계정", "적요", "거래처코드", "거래처", "호수", "금액", "같은 금액 임대보증금 있음", "이 거래처 임대료 배수", "퇴거입주 상태", "바꿀까(사람)"])
for r in sorted(C, key=lambda r: (r["da_date"], r["no_acct"])):
    k = MS.c10(r.get("cd_trade"))
    mult = any(x and a(r) % x == 0 for x in sale[k])
    ws.append([r["da_date"], r["no_acct"], r["ty_gubn"], r["cd_acctit"], r.get("nm_remark"), k, r.get("nm_trade"), MS.room(r.get("nm_trade")), a(r),
               "예" if deps[a(r)] else "", "예(월세 여러 달?)" if mult else "", state.get(k, ""), ""])
for c in ws["I"][1:]: c.number_format = "#,##0"
for col, w in zip("ABCDEFGHIJKLM", (10, 6, 8, 7, 22, 12, 22, 6, 13, 12, 16, 14, 10)): ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
wb.save(OUT)
got = list(openpyxl.load_workbook(OUT).active.iter_rows(min_row=2, values_only=True))
assert len(got) == len(C) and sum(g[8] for g in got) == sum(a(r) for r in C)
print("재검사 통과 —", len(got), "줄, 같은 금액 보증금 있음", sum(g[9] == "예" for g in got), "임대료 배수", sum(bool(g[10]) for g in got),
      "구분", dict(collections.Counter(str(g[2]) for g in got)), "거래처 빈 줄", sum(not str(g[5] or "").strip() for g in got))   # 빈 칸은 None 으로 읽힘(처음엔 'None' 글자로 세어 0 이라 잘못 보고)
print(OUT)
