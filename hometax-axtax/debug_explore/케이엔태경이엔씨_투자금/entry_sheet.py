# 대체전표 입력표(엑셀) — 대체전표안_20260206.txt 금액 그대로, 저장 뒤 차대 재검사. 2026-12-10
import re, openpyxl
from openpyxl.styles import Font, PatternFill
OUT = r"C:\Users\admin\Desktop\케이엔태경이엔씨_대체전표_입력표_20261210.xlsx"
CODE = {"토지": "20100(화면 확인)", "건물": "20200", "건설중인자산": "21400", "이자비용": "93100(화면 확인)", "전력비": "81600"}
txt = open("대체전표안_20260206.txt", encoding="utf-8").read()
def lines(tag):
    blk = txt.split(f"[{tag}]")[1].split("[")[0]
    return [(m.group(1), m.group(2), int(m.group(3))) for m in re.finditer(r" (차|대) (\S+) (\d+)", blk)]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요"])
plan = [("전표1", "2026-02-06", lines("전표1"), "녹촌리 근린생활시설 사용승인(2026.02.06) 건설중인자산 대체"),
        ("전표2", "2026-12-31(확인)", lines("전표2"), "사용승인 후 건설중인자산 계상분 정리")]
for name, dt, ls, rm in plan:
    for side, ac, v in ls:
        ws.append([name, dt, "차변" if side == "차" else "대변", CODE[ac], ac, v, rm])
ws.append([]); ws.append(["보류", "", "", "", "2025-11-01 양덕원리 인건비(건설중인자산에 남음)", int(re.search(r"\[보류\].* (\d+)\n", txt).group(1)), "처리 방법 미정"])
for r in ws.iter_rows(min_row=2):
    if isinstance(r[5].value, int): r[5].number_format = "#,##0"
for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
for col, w in zip("ABCDEFG", (8, 16, 6, 18, 40, 18, 44)): ws.column_dimensions[col].width = w
wb.save(OUT)
# 재검사: 전표별 차=대, 세 덩어리 합 = 시산표 잔액
rows = list(openpyxl.load_workbook(OUT).active.iter_rows(min_row=2, values_only=True))
for n in ("전표1", "전표2"):
    ch = sum(r[5] for r in rows if r[0] == n and r[2] == "차변"); da = sum(r[5] for r in rows if r[0] == n and r[2] == "대변")
    assert ch == da, n
cr = sum(r[5] for r in rows if r[2] == "대변") + [r[5] for r in rows if r[0] == "보류"][0]
assert cr == 6670204988
print("저장", OUT, "— 전표별 차대 같음, 대변합+보류 = 시산표 건설중인자산 잔액")

# 토지·건물 구분 시트: 2026-02-06 까지 건설중인자산 원장 줄마다 어디로 가는지 (plan_0206.py 와 같은 기준)
LAND = re.compile(r"소유권이전|재평가|감정평가|부동산거래|^녹촌리 254-1$|녹촌리 255 외")
wb = openpyxl.load_workbook(OUT); ws = wb.create_sheet("토지·건물 구분")
ws.append(["일자", "번호", "전표", "금액(차-대)", "구분", "거래처", "적요"])
tot = {}
for y in (2024, 2025, 2026):
    for l in open(f"원장대조_{y}.txt", encoding="utf-8"):
        if l.startswith(("합", "전기이월")): continue
        h, tr, rm, gd = l.rstrip("\n").split(" | ")
        dt, no, kind, ch, da = h.split()
        if dt > "20260206": continue
        v = int(ch[1:]) - int(da[1:])
        cls = "보류(양덕원)" if "양덕원" in rm else ("토지" if LAND.search(rm) else ("건물(이자)" if rm.startswith("대출") else "건물"))
        tot[cls] = tot.get(cls, 0) + v
        ws.append([dt, int(no), kind, v, cls, tr, rm])
ws.append([])
for k, v in tot.items(): ws.append(["합", "", "", v, k])
for r in ws.iter_rows(min_row=2):
    if isinstance(r[3].value, int): r[3].number_format = "#,##0"
for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
for col, w in zip("ABCDEFG", (10, 7, 9, 16, 12, 26, 44)): ws.column_dimensions[col].width = w
wb.save(OUT)
e = {r[4]: r[5] for r in openpyxl.load_workbook(OUT)["입력표"].iter_rows(min_row=2, values_only=True) if r[0] == "전표1"}
assert e["토지"] == tot["토지"] and e["건물"] == tot["건물"] + tot["건물(이자)"], "구분 시트 합 ≠ 전표1"
print("구분 시트 줄수", ws.max_row, {k: f"{len(str(abs(v)))}자리" for k, v in tot.items()}, "— 전표1 토지·건물과 같음")
