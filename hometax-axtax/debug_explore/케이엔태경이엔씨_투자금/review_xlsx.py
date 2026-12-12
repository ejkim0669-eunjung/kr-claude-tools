# 검토용 엑셀: ①2026 계정변경 후보 ②건설중인자산 구성(토지·이자·공사 분류 제안) — 읽기만 결과로 작성, 2026-12-10
import re, os, collections, openpyxl
from openpyxl.styles import Font, PatternFill
OUT = r"C:\Users\admin\Desktop\케이엔태경이엔씨_건설중인자산_검토_20261210.xlsx"
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "2026 계정변경 후보"
ws.append(["날짜", "번호", "전표", "지금 계정", "차변", "대변", "현장", "거래처", "적요", "품명", "제안", "사람 결정(O/X)"])
n = collections.Counter()
for l in open("후보_2026_전체.txt", encoding="utf-8"):
    h, tr, rm, gd = l.rstrip("\n").split(" | ")
    dt, no, kind, ac, ch, da, site = h.split()
    sug = "제외(접대비는 자산 안 넣음)" if ac == "81300" else "→ 21400 건설중인자산"
    n[sug] += 1
    ws.append([dt, int(no), kind, ac, int(ch[1:]), int(da[1:]), site, tr, rm, gd, sug, ""])
ws2 = wb.create_sheet("건설중인자산 구성")
ws2.append(["연도", "날짜", "번호", "전표", "차변", "대변", "분류 제안", "거래처", "적요", "품명"])
tot = collections.Counter()
for y in (2024, 2025, 2026):
    for l in open(f"원장대조_{y}.txt", encoding="utf-8"):
        if l.startswith(("합", "전기이월")): continue
        h, tr, rm, gd = l.rstrip("\n").split(" | ")
        dt, no, kind, ch, da = h.split()
        cls = "토지" if re.search("소유권이전|재평가|감정평가|부동산거래", rm) else ("차입원가(이자)" if rm.startswith("대출") else "공사(건물)")
        v = int(ch[1:]) - int(da[1:]); tot[cls] += v
        ws2.append([y, dt, int(no), kind, int(ch[1:]), int(da[1:]), cls, tr, rm, gd])
ws2.append([]); [ws2.append(["합", "", "", "", v, "", k]) for k, v in tot.items()]
for w in (ws, ws2):
    for row in w.iter_rows(min_row=2):
        for cel in row:
            if isinstance(cel.value, int) and cel.column in (5, 6): cel.number_format = "#,##0"
    for cel in w[1]: cel.font = Font(bold=True); cel.fill = PatternFill("solid", fgColor="DDEBF7")
    w.freeze_panes = "A2"
wb.save(OUT)
# 저장 뒤 재검사
wb2 = openpyxl.load_workbook(OUT); a = wb2["2026 계정변경 후보"]; b = wb2["건설중인자산 구성"]
assert a.max_row - 1 == sum(n.values()), "후보 줄 수 다름"
s = sum(r[4] - r[5] for r in b.iter_rows(min_row=2, values_only=True) if isinstance(r[0], int))
assert s == sum(tot.values())
print("저장", OUT); print("후보", dict(n)); print("구성 분류 줄합 확인 OK, 분류별 자릿수", {k: len(str(abs(v))) for k, v in tot.items()})
print("원장 3년 증가합 + 2024 이월(없음) = 시산표?", s == 6670204988)
