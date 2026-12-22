# 지방세 과세증명서(cert_2026) 묶음 ↔ 2026 일반전표 전체 계정 대조(읽기만) — 2026-12-20
# 묶음 합계 또는 세목 금액과 같은 차변 줄을 납부일 ±10일에서 찾음. 결과 = 바탕화면\아이러브 안과 추가자료\아이러브안과_지방세_대조_20261220.xlsx
import sys, os, json, collections, datetime as dt, openpyxl
from openpyxl.styles import PatternFill, Font
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cert_2026 import CERT
GL = r"C:\hometax-axtax\debug_explore\아이러브안과_4대보험예수금\일반전표_2026.json"
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "아이러브 안과 추가자료", "아이러브안과_지방세_대조_20261220.xlsx")
gl = [x for x in json.load(open(GL, encoding="utf-8")) if int(x.get("mn_bungae1") or 0) > 0 and x["ty_gubn"] in ("1", "3")]   # 차변(출금 1·차변 3)
day = lambda s: dt.date(int(s[:4]), int(s[4:6]), int(s[6:8]))
grp = collections.OrderedDict()
for g, s, a, d in CERT: grp.setdefault((g, d), []).append((s, a))
rows, used = [], set()
for (g, d), items in grp.items():
    want = [("묶음합", sum(a for _, a in items))] + [(s, a) for s, a in items]
    hits = []
    for lab, amt in want:
        for i, x in enumerate(gl):
            if i in used or int(x["mn_bungae1"]) != amt: continue
            if abs((day(str(x["da_date"])) - dt.date.fromisoformat(d)).days) <= 10: hits.append((lab, amt, i))
        if hits and lab == "묶음합": break   # 묶음으로 한 줄이면 세목은 안 봄
    for _, _, i in hits: used.add(i)
    if not hits:
        rows.append([g, d, sum(a for _, a in items), "없음", "", "", "", "", "위하고 2026 일반전표에 같은 금액(묶음합·세목) 없음"])
    for lab, amt, i in hits:
        x = gl[i]
        rows.append([g, d, amt, "있음" + ("" if lab == "묶음합" else f"(세목 {lab})"), str(x["da_date"]), int(x["no_acct"]),
                     f'{x["cd_acctit"]} {x["nm_acctit"]}', str(x.get("nm_remark") or "").strip(), str(x.get("nm_trade") or "")])
# 거꾸로: 817 세금과공과 줄 중 증명서에 없는 것
extra = [x for i, x in enumerate(gl) if x["cd_acctit"] == "81700" and i not in used and "건강보험" not in str(x.get("nm_remark")) and "연체금" not in str(x.get("nm_remark"))]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "증명서→위하고"
ws.append(["과세증명서 묶음", "납부일", "금액", "위하고", "전표일", "번호", "계정", "적요", "거래처"])
for r in rows: ws.append(r)
w2 = wb.create_sheet("세금과공과 중 증명서에 없음")
w2.append(["전표일", "번호", "금액", "적요", "거래처"])
for x in extra: w2.append([str(x["da_date"]), int(x["no_acct"]), int(x["mn_bungae1"]), str(x.get("nm_remark") or "").strip(), str(x.get("nm_trade") or "")])
for w, cols in ((ws, (3,)), (w2, (3,))):
    for row in w.iter_rows(min_row=2):
        for j in cols: row[j - 1].number_format = "#,##0"
    for c in w[1]: c.font = Font(bold=True)
    w.freeze_panes = "A2"
for row in ws.iter_rows(min_row=2):
    if row[3].value == "없음":
        for c in row: c.fill = PatternFill("solid", fgColor="F8CBAD")
for col, wd in zip("ABCDEFGHI", (24, 11, 13, 16, 10, 6, 18, 30, 18)): ws.column_dimensions[col].width = wd
for col, wd in zip("ABCDE", (10, 6, 13, 30, 18)): w2.column_dimensions[col].width = wd
wb.save(OUT)
chk = openpyxl.load_workbook(OUT)
assert chk.worksheets[0].max_row - 1 == len(rows) and chk.worksheets[1].max_row - 1 == len(extra)
print("저장:", OUT)
print("증명서 묶음", len(grp), "| 찾음", len({(r[0], r[1]) for r in rows if r[3] != "없음"}), "| 없음", sum(r[3] == "없음" for r in rows))
for r in rows: print(r[0], r[1], "|", r[3], "|", r[6], "|", r[7])
print("세금과공과 중 증명서에 없음", len(extra), [(str(x["da_date"]), int(x["no_acct"])) for x in extra])
