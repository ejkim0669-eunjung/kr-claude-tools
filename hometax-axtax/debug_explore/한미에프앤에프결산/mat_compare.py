# -*- coding: utf-8 -*-
"""엑셀만: 원재료 153·부재료 162 2025↔2026 비교 (ledger_mat_2025/2026.json) → 바탕화면 한미에프앤에프_원재료_부재료_2025비교_YYYYMMDD.xlsx
요약·거래처 비교·확인할 줄. 판정(FLAG)은 품명으로 본 짐작."""
import sys, os, json, datetime, collections
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import outdir
OUT = outdir.out("mat", f"한미에프앤에프_원재료_부재료_2025비교_{datetime.date.today():%Y%m%d}.xlsx")
NM = {"15300": "원재료", "16200": "부재료"}
# (연도, 계정, 거래처 낱말) → (판정, 이유)
FLAG = {(2026, "16200", "카스인바이오"): ("원재료로 변경 후보", "효모추출물 분말 — 2025엔 같은 품목((주)양지)을 원재료로 처리"),
        (2026, "16200", "동보식품"): ("원재료로 변경 후보", "떡볶이 분말·시즈닝(식품) — 받은 그대로 되팔면 상품, 회사 확인"),
        (2026, "16200", "현대켐"): ("부재료 유지(짐작)", "시즈닝 20g 개당 20~25원 → 인쇄 포장재"),
        (2026, "16200", "제이엔제이푸드"): ("부재료 유지(짐작)", "파우치 60g 개당 45원 → 포장 파우치"),
        (2026, "15300", "지지티에스"): ("부재료로 변경 후보", "판(SHEET) — 포장재로 보임, 회사 확인"),
        (2026, "15300", "애경산업"): ("확인", "생활용품 회사, 적요 품명 없음 — 세제면 소모품"),
        (2026, "15300", "영림바이오텍"): ("확인", "퍼팩트리퀴드 — 세척·소독제면 소모품"),
        (2026, "15300", "서부 유통"): ("확인", "적요 품명 없음"),
        (2026, "15300", "유진에프엔디"): ("확인", "적요 품명 없음")}
def rows(y, c):
    return [r for r in json.load(open(os.path.join(HERE, f"ledger_mat_{y}.json"), encoding="utf-8"))[c]["rows"]
            if r.get("da_date") and "계 ]" not in (r.get("nm_remark") or "")]
amt = lambda r: float(r.get("mn_bungae_cha") or 0) - float(r.get("mn_bungae_dae") or 0)
R = {(y, c): rows(y, c) for y in (2025, 2026) for c in NM}
MON = {y: json.load(open(os.path.join(HERE, f"ledger_mat_{y}.json"), encoding="utf-8"))["15300"]["m"] for y in (2025, 2026)}
# [대조] 원장 매입 = 결산자료입력 '(2). 당기 ○재료 매입액' (인자: 2026 그리드 json, 기본 grid_확인_MM.json · 2025 = grid_2025.json)
GRID = {2026: sys.argv[1] if len(sys.argv) > 1 else f"grid_확인_{MON[2026]:02d}.json", 2025: "grid_2025.json"}
for y, gf in GRID.items():
    g = {x["nm_item"].strip(): x for x in json.load(open(os.path.join(HERE, gf), encoding="utf-8"))}
    for c, k in (("15300", "(2). 당기 원재료 매입액"), ("16200", "(2). 당기 부재료 매입액")):
        led = round(sum(amt(r) for r in R[(y, c)] if not (r.get("nm_remark") or "").startswith(("원재료사용분", "부재료사용분"))))
        if led != round(float(g[k]["p1"] or 0)): raise SystemExit(f"[대조] {y} {NM[c]} 원장 매입 ≠ 결산자료입력 ({gf}) — 원장 기간·그리드 달 확인")
print("[대조] 두 해 원재료·부재료 원장 매입 = 결산자료입력 매입액")
buy = lambda rs: [r for r in rs if not (r.get("nm_remark") or "").startswith(("원재료사용분", "부재료사용분"))]
def flag(y, c, t):
    for (fy, fc, k), v in FLAG.items():
        if fy == y and fc == c and k in t: return v
    return None

wb = Workbook(); ws = wb.active; ws.title = "요약"
ws.append(["계정", "연도", "기간", "매입(차변−대변, 사용분 대체 뺌)", "월평균", "그중 음수 줄(의제 차감·반품)", "거래처 수", "줄 수"])
for c in NM:
    for y in (2025, 2026):
        b = buy(R[(y, c)])
        ws.append([NM[c], y, f"1~{MON[y]}월", sum(amt(r) for r in b), sum(amt(r) for r in b) / MON[y],
                   sum(amt(r) for r in b if amt(r) < 0),
                   len({(r.get("nm_trade") or "").strip() for r in b}), len(b)])
ws.append([]); ws.append(["※ '의제매입세액 원재료차감' 적요 양수 줄 = 면세 원재료 매입(매입에 넣음). 두 해 매입 = 그 해 결산자료입력 '당기 매입액'과 같음(아래 [대조] 검사)."])
ws.append([f"※ 월평균 = 원장 기간 달 수로 나눔(2025 {MON[2025]}개월, 2026 {MON[2026]}개월). 판정은 품명으로 본 짐작 — 회사에 용도 확인"])

w2 = wb.create_sheet("거래처 비교")
w2.append(["거래처", "2025 원재료", "2025 부재료", "2026 원재료", "2026 부재료", "구분", "판정", "이유"])
V = collections.defaultdict(lambda: collections.defaultdict(float))
for (y, c), rs in R.items():
    for r in buy(rs): V[(r.get("nm_trade") or "").strip()][(y, c)] += amt(r)
for n, d in sorted(V.items(), key=lambda x: (-(x[1][(2026, "16200")] + x[1][(2025, "16200")] > 0), -sum(x[1].values()))):
    y5, y6 = any(k[0] == 2025 for k in d), any(k[0] == 2026 for k in d)
    gu = "두 해" if y5 and y6 else "2026 신규" if y6 else "2026 없음"
    f = next((flag(y, c, n) for (y, c) in d if flag(y, c, n)), None) or ("", "")
    w2.append([n, d[(2025, "15300")], d[(2025, "16200")], d[(2026, "15300")], d[(2026, "16200")], gu, *f])
    if "변경" in f[0]: w2.cell(w2.max_row, 7).fill = PatternFill("solid", fgColor="FCE4D6")
    elif f[0] == "확인": w2.cell(w2.max_row, 7).fill = PatternFill("solid", fgColor="FFF2CC")

w3 = wb.create_sheet("확인할 줄")
w3.append(["연도", "계정", "일자", "거래처", "적요(품명)", "금액", "판정", "이유"])
for (y, c), rs in R.items():
    for r in rs:
        f = flag(y, c, (r.get("nm_trade") or "").strip())
        if f: w3.append([y, NM[c], r["da_date"], r.get("nm_trade"), r.get("nm_remark"), amt(r), *f])
w4 = wb.create_sheet("부재료 두 해 줄")
w4.append(["연도", "일자", "거래처", "적요(품명)", "금액"])
for y in (2025, 2026):
    for r in buy(R[(y, "16200")]): w4.append([y, r["da_date"], r.get("nm_trade"), r.get("nm_remark"), amt(r)])
for s, wd in ((ws, (8, 6, 12, 20, 16, 16, 10, 8)), (w2, (28, 15, 15, 15, 15, 10, 18, 55)), (w3, (6, 8, 7, 24, 50, 14, 18, 55)), (w4, (6, 7, 24, 50, 14))):
    for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
    for i, w in enumerate(wd): s.column_dimensions[chr(65 + i)].width = w
    for row in s.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, float): c.number_format = "#,##0"
wb.save(OUT)

# 재검사: 거래처 비교 각 열 합 = 요약 매입, 확인할 줄 수 = FLAG 에 걸린 원장 줄 수
chk = load_workbook(OUT); s2 = chk["거래처 비교"]; s1 = chk["요약"]
for col, (y, c) in zip((2, 3, 4, 5), ((2025, "15300"), (2025, "16200"), (2026, "15300"), (2026, "16200"))):
    tot = sum(s2.cell(r, col).value or 0 for r in range(2, s2.max_row + 1))
    want = next(s1.cell(r, 4).value for r in range(2, 6) if s1.cell(r, 1).value == NM[c] and s1.cell(r, 2).value == y)
    assert round(tot) == round(want), (y, c, tot, want)
n3 = chk["확인할 줄"].max_row - 1
assert n3 == sum(1 for (y, c), rs in R.items() for r in rs if flag(y, c, (r.get("nm_trade") or "").strip()))
assert chk["부재료 두 해 줄"].max_row - 1 == len(buy(R[(2025, "16200")])) + len(buy(R[(2026, "16200")]))
cnt = collections.Counter(chk["확인할 줄"].cell(r, 7).value for r in range(2, n3 + 2))
print("[재검사] 통과 · 거래처", s2.max_row - 1, "곳 · 확인할 줄", n3, dict(cnt))
print("저장:", OUT)
