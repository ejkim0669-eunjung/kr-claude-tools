"""10·11월 기장료는 있고 12월 기장료가 없는 거래처 → 바탕화면 엑셀 (ledger.json·saac0103.json 만 읽음)."""
import os, sys, collections, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); sys.stdout.reconfigure(encoding="utf-8")
import plan as X
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "세무법인역삼_12월 기장료 미발행 거래처_20261224.xlsx")
if not os.path.isdir(os.path.dirname(OUT)): raise SystemExit("바탕화면 경로 없음")
by = collections.defaultdict(lambda: collections.defaultdict(list)); dec = collections.defaultdict(list)
for r in X.led:
    m = str(r["da_date_all"])[:6]
    if "기장" in (r["nm_remark"] or ""): by[r["cd_trade"]][m].append(r)
    elif m == "202612": dec[r["cd_trade"]].append(r["nm_remark"])
biz = {r["cd_trade"]: r["no_bisocial"] for r in X.S}
amt = lambda L: sum(int(float(r["mn_bungae_cha"])) for r in L); day = lambda L: ", ".join(sorted(f"{str(r['da_date_all'])[4:6]}/{str(r['da_date_all'])[6:]}" for r in L))
rows = []
for t, M in by.items():
    if not (M["202610"] and M["202611"] and not M["202612"]): continue
    a, b = M["202610"], M["202611"]; note = []
    if amt(b) < 0: note.append("11월은 10월분 마이너스 발행(취소로 보임)")
    elif amt(a) != amt(b): note.append("10월·11월 금액 다름")
    if len(a) > 1 or len(b) > 1: note.append("한 달에 2건 이상")
    if day(b) == "11/30": note.append("11월분이 말일(11/30) 발행")
    if dec[t]: note.append("12월에 다른 품목 있음: " + ", ".join(dec[t]))
    d = {r["nm_dept"] for r in b}; assert len(d) == 1 and None not in d, (t, d)
    n = str(biz.get(t) or ""); n = f"{n[:3]}-{n[3:5]}-{n[5:]}" if len(n) == 10 and n.isdigit() else n
    rows.append([d.pop(), t[-5:], b[0]["nm_trade"], n, "외상매출금(인센)" if b[0]["code"] == "112" else "외상매출금", day(a), amt(a), day(b), amt(b), " / ".join(note)])
rows.sort(key=lambda r: (r[0], r[2]))
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "12월 미발행"
ws["A1"] = "세무법인 역삼 — 12월 기장료 세금계산서가 없는 거래처"; ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "기준: 2026-12-24 위하고 본점 원장. 10월·11월 기장료가 모두 있고 12월분이 없는 곳. 금액은 부가세 포함. 발행 전인지 수집이 안 된 것인지는 확인하지 않음."
H = ["번호", "담당", "코드", "거래처", "사업자번호", "차변계정", "10월 일자", "10월 금액", "11월 일자", "11월 금액", "비고"]
ln = Side(style="thin", color="BFBFBF"); box = Border(ln, ln, ln, ln)
ws.append([]); ws.append(H)
for i, r in enumerate(rows, 1): ws.append([i] + r)
last = 4 + len(rows)
for row in ws.iter_rows(min_row=4, max_row=last):
    for c in row:
        c.border = box; c.alignment = Alignment(horizontal="left" if c.column in (4, 11) and c.row > 4 else "right" if c.column in (8, 10) and c.row > 4 else "center", vertical="center")
        if c.row == 4: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
        elif c.column in (8, 10): c.number_format = "#,##0;[Red]-#,##0"
for k, w in zip("ABCDEFGHIJK", (6, 14, 8, 32, 15, 18, 11, 13, 11, 13, 44)): ws.column_dimensions[k].width = w
ws.auto_filter.ref = f"A4:K{last}"; ws.freeze_panes = "A5"
ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.print_title_rows = "4:4"
s = ws.cell(4, 13, "담당"); ws.cell(4, 14, "곳 수")
for i, (k, _) in enumerate(sorted(collections.Counter(r[0] for r in rows).items()), 5): ws.cell(i, 13, k); ws.cell(i, 14, f'=COUNTIF($B$5:$B${last},M{i})')
for row in ws.iter_rows(min_row=4, max_row=i, min_col=13, max_col=14):
    for c in row: c.border = box; c.alignment = Alignment(horizontal="center"); c.font = Font(bold=c.row == 4)
ws.column_dimensions["M"].width = 14; ws.print_area = f"A1:K{last}"
wb.save(OUT)
R = [list(x) for x in openpyxl.load_workbook(OUT).active.iter_rows(min_row=5, max_row=last, min_col=2, max_col=11, values_only=True)]
print("재검사", [[v or "" for v in r] for r in R] == [[v or "" for v in r] for r in rows], len(R), "곳", collections.Counter(r[0] for r in rows))
print("사업자번호 빈칸", sum(not r[3] for r in rows), "비고", collections.Counter(r[9] for r in rows), len({r[1] for r in rows})); print(OUT)
