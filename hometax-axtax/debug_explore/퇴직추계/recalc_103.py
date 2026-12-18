"""Code 103 육아휴직자(2026-06-17~) 퇴직급여추계액 다시 계산 → 엑셀. 원자료 = SWSA0105 detail 응답(e0.json=2026, e2025.json=2025)."""
import json, datetime as dt
from openpyxl import Workbook
D = r"C:\hometax-axtax\debug_explore\퇴직추계"
g26 = {x["nm_code"] + x["cd_code"]: x for x in json.load(open(D + r"\e0.json", encoding="utf-8"))["grp1"] if x["idx"] == "1"}
g25 = {x["nm_code"] + x["cd_code"]: x for x in json.load(open(D + r"\e2025.json", encoding="utf-8"))["grp1"] if x["idx"] == "1"}
tot26 = {x["title"].replace(" ", ""): x for x in json.load(open(D + r"\e0.json", encoding="utf-8"))["grp2"]}["지급액계"]
m = lambda g, k, n: g.get(k, {}).get(f"mon_{n}") or 0
BONUS, ANNUAL = {"상여102"}, {"연차수당210"}
PAY = {"기본급101", "식대200"}           # 사용자 지정(2026-12-14): 3개월 임금은 기본급+식대만
def pay(n):
    return sum(m(g26, k, n) for k in PAY)
start, leave, base = dt.date(2023, 10, 16), dt.date(2026, 6, 17), dt.date(2026, 12, 31)
p0 = dt.date(2026, 3, 17)
mar = pay(3) * 15 / 31                       # 3/17~3/31 만 일할
three = mar + pay(4) + pay(5) + pay(6)       # 6월분은 6/1~6/16 일할 지급분(기본급 16/30 확인)
days3 = (leave - p0).days                    # 92
bonus12 = sum(m(g25, k, n) for k in BONUS for n in range(6, 13)) + sum(m(g26, k, n) for k in BONUS for n in range(1, 7))
annual12 = sum(m(g26, k, n) for k in ANNUAL for n in range(1, 7)) + sum(m(g25, k, n) for k in ANNUAL for n in range(6, 13))
months = 39                                  # 화면 근속월수 그대로
svc_days = (base - start).days + 1
rows = []
for label, ann in (("A. 화면 방식(상여만 3/12)", 0), ("B. A + 연차수당 3/12", annual12)):
    std = int((three + bonus12 * 3 / 12 + ann * 3 / 12) / 3)
    rows.append((label, std, int(std * months / 12)))
avg_day = (three + bonus12 * 3 / 12 + annual12 * 3 / 12) / days3
rows.append(("C. 법정 일할(평균임금×30×근속일/365, 연차 포함)", round(avg_day, 2), int(avg_day * 30 * svc_days / 365)))
assert days3 == 92 and three > 0 and bonus12 > 0
wb = Workbook(); ws = wb.active; ws.title = "Code103 재계산"
for r in [("항목", "값"), ("휴직 시작", str(leave)), ("산정기간", f"{p0} ~ {leave - dt.timedelta(1)} ({days3}일)"),
          ("3월 일할(15/31)", round(mar)), ("4월", pay(4)), ("5월", pay(5)), ("6월(6/1~16)", pay(6)), ("3개월 임금 계", round(three)),
          ("상여 12개월(2025-06~2026-06 귀속)", bonus12), ("연차수당 12개월", annual12),
          ("근속월수(화면)", months), ("근속일수", svc_days), ("", ""), ("방식", "기준급여(월)/1일평균임금", "추계액")] + rows:
    ws.append(list(r))
ws.column_dimensions["A"].width = 46; ws.column_dimensions["B"].width = 26; ws.column_dimensions["C"].width = 16
f = D + r"\아이러브안과_Code103_육아휴직_퇴직추계_재계산_기본급식대.xlsx"; wb.save(f)
SCREEN_TOTAL, SCREEN_103 = 427854287, 395414
for lab, _, amt in rows:
    print(lab, "| 추계액 자릿수", len(str(amt)), "| 합계 자릿수", len(str(SCREEN_TOTAL - SCREEN_103 + amt)))
print("저장", f)
