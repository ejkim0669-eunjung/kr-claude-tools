# -*- coding: utf-8 -*-
"""엑셀만: 2026 부재료(162) 줄 ↔ 2025 원재료(153)·부재료 거래처 → 원재료로 바꿀 후보. 입력 ledger_mat_2025/2026.json(ledger_mat.py·요청 기간 바꿔 읽음)
→ 바탕화면 한미에프앤에프_부재료_원재료_검토_YYYYMMDD.xlsx. 판정은 품명·단가로 본 짐작."""
import sys, os, json, datetime, collections
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.join(os.path.expanduser("~"), "Desktop", f"한미에프앤에프_부재료_원재료_검토_{datetime.date.today():%Y%m%d}.xlsx")
# 거래처 낱말 → (판정, 이유). 없는 거래처는 '작년과 같음/확인'
JUDGE = {"동보식품": ("원재료로 변경 후보", "떡볶이 분말(식품 원료) — 완제품 그대로 팔면 상품, 묻기"),
         "카스인바이오": ("원재료로 변경 후보", "효모추출물 분말 kg 단위(식품 원료)"),
         "현대켐": ("부재료 유지(짐작)", "시즈닝파우더 20g 개당 20~25원 → 인쇄 포장재로 보임"),
         "제이엔제이푸드": ("부재료 유지(짐작)", "파우치 60g 개당 45원 → 포장 파우치로 보임")}
def rows(y, c):
    d = json.load(open(os.path.join(HERE, f"ledger_mat_{y}.json"), encoding="utf-8"))[c]["rows"]
    return [r for r in d if r.get("da_date") and "계 ]" not in (r.get("nm_remark") or "")]
amt = lambda r: float(r.get("mn_bungae_cha") or 0)
def tot(rs):
    g = collections.defaultdict(float)
    for r in rs: g[(r.get("nm_trade") or "").strip()] += amt(r)
    return g
b6, b5, a5, a6 = rows(2026, "16200"), rows(2025, "16200"), rows(2025, "15300"), rows(2026, "15300")
T = {k: tot(v) for k, v in (("b6", b6), ("b5", b5), ("a5", a5), ("a6", a6))}
def judge(name):
    for k, v in JUDGE.items():
        if k in name: return v
    return ("부재료 유지", "2025에도 부재료 거래처") if T["b5"].get(name) else ("확인", "2025에 없는 거래처")

wb = Workbook(); ws = wb.active; ws.title = "거래처 요약"
ws.append(["거래처", "2026 부재료(11월까지)", "2025 부재료", "2025 원재료", "2026 원재료", "판정", "이유"])
for n, v in sorted(T["b6"].items(), key=lambda x: -x[1]):
    j = judge(n); ws.append([n, v, T["b5"].get(n, 0), T["a5"].get(n, 0), T["a6"].get(n, 0), *j])
    if "변경" in j[0]: ws.cell(ws.max_row, 6).fill = PatternFill("solid", fgColor="FCE4D6")
ws.append([]); ws.append(["합계", sum(T["b6"].values()), sum(T["b5"].values())])
cand = sum(v for n, v in T["b6"].items() if "변경" in judge(n)[0])
ws.append(["변경 후보 합", cand]); ws.append(["후보 옮긴 뒤 2026 부재료", sum(T["b6"].values()) - cand])
ws.append(["※ 금액 = 원장 차변(매입). 2025 부재료는 12월까지 1년, 2026 은 11월까지. 판정은 품명·단가로 본 짐작 — 회사에 품목 용도 확인"])
w2 = wb.create_sheet("2026 부재료 줄")
w2.append(["일자", "거래처", "적요(품명)", "금액", "판정", "이유"])
for r in b6:
    w2.append([r["da_date"], r.get("nm_trade"), r.get("nm_remark"), amt(r), *judge((r.get("nm_trade") or "").strip())])
for s in (ws, w2):
    for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
    for row in s.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, float): c.number_format = "#,##0"
for col, wd in zip("ABCDEFG", (24, 18, 16, 16, 16, 20, 50)): ws.column_dimensions[col].width = wd
for col, wd in zip("ABCDEF", (8, 24, 50, 15, 20, 50)): w2.column_dimensions[col].width = wd
wb.save(OUT)

# 재검사: 줄 금액 합 = 거래처 합 = 원장 차변 합, 줄 수
chk = load_workbook(OUT)
s2 = sum(chk["2026 부재료 줄"].cell(r, 4).value for r in range(2, chk["2026 부재료 줄"].max_row + 1))
s1 = sum(chk["거래처 요약"].cell(r, 2).value for r in range(2, 2 + len(T["b6"])))
assert round(s2) == round(s1) == round(sum(map(amt, b6))), (s1, s2)
assert chk["2026 부재료 줄"].max_row - 1 == len(b6)
print("[재검사] 통과 · 2026 부재료", len(b6), "줄,", len(T["b6"]), "거래처 · 변경 후보",
      sum(1 for n in T["b6"] if "변경" in judge(n)[0]), "곳", sum(1 for r in b6 if "변경" in judge((r.get('nm_trade') or '').strip())[0]), "줄")
print("저장:", OUT)
