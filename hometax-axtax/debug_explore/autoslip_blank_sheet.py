# -*- coding: utf-8 -*-
"""autoslip_safe_run.py --dry --items 통장 이 남긴 빈코드 jsonl(최신) → 바탕화면 엑셀. 위하고에 안 붙음. 2026-12-25"""
import collections, datetime, glob, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
sys.stdout.reconfigure(encoding="utf-8"); H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(H))
import wehago_autoslip_send_axtax as A
NEED = {"미수금", "미지급금", "외상매출금", "외상매입금", "공사미수금"}   # 채권채무 = 거래처코드 필요
RECENT = "20261222"   # 앞선 전체 전송(12-21 밤) 뒤 날짜
no = {n: i for i, _, n, _ in A.load_targets(set())}
D = [json.loads(l) for l in open(sorted(glob.glob(H + "/autoslip_빈코드_*.jsonl"))[-1], encoding="utf-8")]
rows = [[no[d["name"]], d["name"], "필요" if r["sang"] in NEED else "확인", "12/22 이후" if r["d"] >= RECENT else "", f"{r['d'][:4]}-{r['d'][4:6]}-{r['d'][6:8]}", r["acct"], r["good"], r["nm"], "입금" if r["dep"] else "출금", r["dep"] or r["wd"], r["sang"]] for d in D for r in d["rows"]]
rows.sort(key=lambda r: (r[0], r[2] != "필요", r[4]), reverse=False)
wb = openpyxl.Workbook(); s = wb.active; s.title = "요약"
s.append(["명단번호", "상호", "빈 코드", "채권채무(코드 필요)", "그 밖 계정(확인)", "그중 12/22 이후", "통장 전송완료 전체"])
for d in D:
    m = [r for r in rows if r[0] == no[d["name"]]]
    s.append([no[d["name"]], d["name"], len(m), sum(r[2] == "필요" for r in m), sum(r[2] == "확인" for r in m), sum(r[3] != "" for r in m), d["sent"]])
s.append(["합계", ""] + [sum(s.cell(i, c).value for i in range(2, 2 + len(D))) for c in range(3, 8)])
for t in ("자동전표 통장 화면의 '전송완료' 줄 중 거래처코드 칸이 빈 줄 (10월 이후, 2026-12-25 조회)", "'12/22 이후' = 오늘 보낸 줄일 가능성이 높은 것(짐작). 그 앞 날짜 줄은 오늘 것인지 구분 못 함", "전송 뒤 일반전표에서 코드를 넣었어도 이 화면에는 빈칸으로 보일 수 있음 — 장부 현재 상태는 따로 확인"):
    s.append([]) if t.startswith("자동") else None; s.append([t])
w = wb.create_sheet("목록"); w.append(["명단번호", "상호", "거래처코드", "최근", "일자", "계좌순번", "적요", "거래처명(화면)", "입출금", "금액", "상대계정"])
for r in rows: w.append(r)
for i, r in enumerate(rows, 2):
    w.cell(i, 10).number_format = "#,##0"
    if r[2] == "필요": w.cell(i, 3).fill = PatternFill("solid", fgColor="FFF2CC")
for x, W in ((s, [10, 34, 10, 20, 18, 16, 18]), (w, [10, 30, 11, 12, 12, 9, 34, 22, 8, 15, 24])):
    for c in x[1]: c.font = Font(bold=True)
    for i, v in enumerate(W): x.column_dimensions[chr(65 + i)].width = v
    x.freeze_panes = "A2"
w.auto_filter.ref = w.dimensions
out = rf"C:\Users\admin\Desktop\자동전표 통장 빈 거래처코드_{datetime.date.today():%Y%m%d}.xlsx"; wb.save(out)
v = list(openpyxl.load_workbook(out)["목록"].values)[1:]
assert len(v) == sum(len(d["rows"]) for d in D) and sum(r[9] for r in v) == sum((r["dep"] or r["wd"]) for d in D for r in d["rows"])
print("재검사 맞음", len(v), "줄 / 필요", sum(r[2] == "필요" for r in v), "/ 12/22 이후", sum(r[3] == "12/22 이후" for r in v), "/ 필요+최근", sum(r[2] == "필요" and bool(r[3]) for r in v)); print(out)
for r in list(wb["요약"].values)[1:len(D) + 2]: print(r[0], r[2:])
