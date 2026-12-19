# -*- coding: utf-8 -*-
"""읽기만: pdf_pay.PAY(국세·지방세 납부) ↔ 위하고 일반전표(slip_2025/2026.json) 금액·날짜 대조 → 바탕화면 한미에프앤에프_세금납부_위하고대조_YYYYMMDD.xlsx
판정: 같음(납부일 전표에 같은 금액) / 날짜다름(±20일 안 같은 금액) / 묶음(같은 날 여러 건 합 = 전표 한 줄) / 없음."""
import sys, os, json, datetime as dt
from collections import defaultdict
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); sys.stdout.reconfigure(encoding="utf-8")
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from pdf_pay import PAY

rows = []
for y in (2025, 2026):
    f = os.path.join(HERE, f"slip_{y}.json")
    if os.path.exists(f): rows += json.load(open(f, encoding="utf-8"))
D = lambda s: dt.date.fromisoformat(s)
def rd(r): return dt.date(int(r["year"]), int(r["month"]), int(r["day"]))
lines = [dict(d=rd(r), no=r.get("no_acct"), acct=f'{str(r.get("cd_acctit"))[:3]} {r.get("nm_acctit") or ""}', rem=r.get("nm_remark") or "",
              trade=r.get("nm_trade") or "", dr=int(r.get("mn_bungae1") or 0), cr=int(r.get("mn_bungae2") or 0)) for r in rows if r.get("month")]  # 그리드 끝 빈 입력줄 뺌
years_read = sorted({l["d"].year for l in lines})

def find(amt, day, win):
    """amt 와 같은 차변 줄 → 없으면 대변 줄 (출금 통장 줄), 날짜 가까운 순"""
    for side in ("dr", "cr"):
        c = [l for l in lines if l[side] == amt and abs((l["d"] - day).days) <= win]
        if c: return sorted(c, key=lambda l: abs((l["d"] - day).days)), side
    return [], None

res, used = [], set()
for p in PAY:
    kind, nm, ym, day, amt = p
    if D(day).year not in years_read: res.append((p, "안 읽음", [])); continue
    c, side = find(amt, D(day), 0)
    if c: res.append((p, "같음", c)); continue
    c, side = find(amt, D(day), 20)
    res.append((p, "날짜다름" if c else "없음", c))

# 같은 날 '없음' 여러 건 합 = 전표 한 줄이면 묶음
byday = defaultdict(list)
for i, (p, st, c) in enumerate(res):
    if st == "없음": byday[p[3]].append(i)
for day, idx in byday.items():
    if len(idx) < 2: continue
    tot = sum(res[i][0][4] for i in idx)
    c, side = find(tot, D(day), 20)
    if c:
        for i in idx: res[i] = (res[i][0], f"묶음({len(idx)}건 합)", c)

wb = Workbook(); ws = wb.active; ws.title = "대조"
ws.append(["구분", "세목", "귀속/부과", "납부일(PDF)", "금액(PDF)", "판정", "전표일", "전표번호", "계정", "적요", "거래처", "차변", "대변", "후보 줄 수", "메모"])
# 2026-12-18 '없음' 4건 손으로 더 찾아본 결과 (납부일, 세목 앞글자) → 메모
NOTE = {("2025-01-14", "자동차세 66무7033"): "같은 날 전표9 '7033자동차세(연납)' 817 있음 — 금액이 PDF 보다 큼(차이 확인)",
        ("2025-06-27", "면허세 가설건축물"): "±20일·적요 '가설' 전표 없음 (7/10 가설건축물 취득세만 있음) — 장부 누락 짐작",
        ("2026-03-26", "등록면허세 등록"): "같은 금액·본세·교육세 금액 전표 없음, 적요 '등록' 없음 — 장부 누락 짐작",
        ("2026-12-09", "등록면허세 등록"): "같은 금액·본세·교육세 금액 전표 없음 — 12월 아직 미입력일 수 있음"}
col = {"같음": None, "날짜다름": "FFF2CC", "없음": "F8CBAD", "안 읽음": "D9D9D9"}
for p, st, c in res:
    l = c[0] if c else {}
    ws.append([*p[:4], p[4], st, l.get("d"), l.get("no"), l.get("acct"), l.get("rem"), l.get("trade"), l.get("dr"), l.get("cr"), len(c), NOTE.get((p[3], p[1]), "후보 여럿 — 같은 날 같은 금액 줄" if len(c) > 1 else "")])
    fill = col.get(st, "DDEBF7")
    if fill:
        for cell in ws[ws.max_row]: cell.fill = PatternFill("solid", fgColor=fill)
for r in ws.iter_rows(min_row=2):
    for k in (4, 11, 12): r[k].number_format = "#,##0"
    r[6].number_format = "yyyy-mm-dd"
for k, wdt in zip("ABCDEFGHIJKLMNO", (7, 22, 10, 12, 13, 14, 11, 8, 18, 30, 16, 13, 13, 9, 50)): ws.column_dimensions[k].width = wdt
ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
for c in ws[1]: c.font = Font(bold=True)
out = os.path.join(os.path.expanduser("~"), "Desktop", f"한미에프앤에프_세금납부_위하고대조_{dt.date.today():%Y%m%d}.xlsx")
wb.save(out)

cnt = defaultdict(int)
for _, st, _ in res: cnt[st.split("(")[0]] += 1
print("읽은 전표", len(lines), "줄 / 해", years_read)
print("판정", dict(cnt)); print("저장", out)
# 재검사: 저장본 다시 열어 줄 수·금액 합이 PAY 와 같은지
from openpyxl import load_workbook
w2 = load_workbook(out).active
assert w2.max_row - 1 == len(PAY) and sum(r[4].value for r in w2.iter_rows(min_row=2)) == sum(p[4] for p in PAY), "저장본 재검사 틀림"
print("재검사: 줄 수·금액 합 PDF 와 같음")
