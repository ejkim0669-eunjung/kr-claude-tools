# -*- coding: utf-8 -*-
"""한국대학봉사회 임대보증금(29400) 거래처 빈 줄 → 거래처 후보 (2026-12-08, 읽기만)
근거 ① 적요(한글만) 안에 거래처 이름(호수 뺀 것, 2자↑)이 들어 있음 — 매출·일반전표 거래처
     ② 적요의 호수 → 그 줄 날짜 앞뒤 2달 안에 그 호수로 임대료가 청구된 거래처
     ③ 금액 = 다른 임대보증금 줄(거래처 있는)의 금액과 같은 거래처
셋을 모아 후보가 하나면 '하나', 여럿이면 '여럿'. 바탕화면 엑셀 + 재검사."""
import sys, os, re, json, collections, unicodedata
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
import move_inout_sheet as MS
sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "한국대학봉사회_보증금_거래처후보_2026.xlsx")
D = json.load(open(MS.GL, encoding="utf-8")); S = json.load(open(MS.SLIPS, encoding="utf-8"))
a = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
nm = lambda s: re.sub(r"[^가-힣]", "", re.sub(r"\d+\s*호", "", unicodedata.normalize("NFKC", str(s or ""))))
mo = lambda d: int(str(d)[4:6])
names = {}                                     # 매출 거래처: 코드 → 이름
room_m = collections.defaultdict(set)          # (호수, 달) → 코드
for s in S:
    if str(s["ty_mth"]) == "1" and "임대료" in str(s.get("nm_good")):
        k = MS.c10(s["cd_trade"]); names[k] = s.get("nm_trade")
        room_m[(MS.room(s["nm_good"]), mo(s["da_date"]))].add(k)
dep_amt = collections.defaultdict(set)
for r in D:
    if r["cd_acctit"] == "29400" and (r.get("cd_trade") or "").strip():
        dep_amt[a(r)].add(MS.c10(r["cd_trade"])); names.setdefault(MS.c10(r["cd_trade"]), r.get("nm_trade"))
for r in D:   # 미수금 줄 거래처 이름도(임차인 대부분이 미수금 거래처)
    if (r.get("cd_trade") or "").strip():
        names.setdefault(MS.c10(r["cd_trade"]), r.get("nm_trade"))
B = sorted([r for r in D if r["cd_acctit"] == "29400" and not (r.get("cd_trade") or "").strip()], key=lambda r: (r["da_date"], r["no_acct"]))
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "거래처후보"
ws.append(["날짜", "전표", "구분(3반환·4받음)", "적요", "금액", "근거:이름", "근거:호수", "근거:같은금액", "판정", "후보 코드", "후보 거래처", "넣을까(사람)"])
st = collections.Counter()
for r in B:
    rn, rr, m = nm(r.get("nm_remark")), MS.room(r.get("nm_remark")), mo(r["da_date"])
    by_n = {k for k, v in names.items() if rn and len(nm(v)) >= 2 and nm(v) in rn}   # 적요 안에 거래처 이름(호수 뺀 것)이 들어 있음
    if len(by_n) > 1:   # 더 긴 이름이 맞으면 그것만(예: '김진' 과 '김진영')
        L = max(len(nm(names[k])) for k in by_n); by_n = {k for k in by_n if len(nm(names[k])) == L}
    by_r = set().union(*[room_m.get((rr, x), set()) for x in range(m - 2, m + 3)]) if rr else set()
    by_a = dep_amt.get(a(r), set())
    if by_n:
        c = by_n & by_r if by_r and by_n & by_r else by_n   # 이름이 기준, 호수가 맞으면 좁힘
    else:
        c = by_r if by_r else set()
    judge = "하나" if len(c) == 1 else "여럿" if c else "없음"
    st[judge] += 1
    ws.append([r["da_date"], r["no_acct"], r["ty_gubn"], r.get("nm_remark"), a(r), len(by_n), len(by_r), len(by_a), judge,
               ", ".join(sorted(c)), ", ".join(str(names.get(k)) for k in sorted(c)), ""])
for c in ws["E"][1:]: c.number_format = "#,##0"
for col, w in zip("ABCDEFGHIJKL", (10, 6, 10, 22, 13, 9, 9, 11, 7, 24, 30, 10)): ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
try:
    wb.save(OUT)
except PermissionError:   # 엑셀로 열려 있음 → 시각 붙여 따로
    import datetime
    OUT = OUT.replace(".xlsx", f"_{datetime.datetime.now():%H%M}.xlsx"); wb.save(OUT)
got = list(openpyxl.load_workbook(OUT).active.iter_rows(min_row=2, values_only=True))
assert len(got) == len(B) and sum(g[4] for g in got) == sum(a(r) for r in B)
print("재검사 통과 —", len(got), "줄", dict(st))
print(OUT)
