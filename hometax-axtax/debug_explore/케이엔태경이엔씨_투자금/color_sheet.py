# 건설중인자산(21400) 2024~2026 계정별원장 줄 → 토지·건물 등 구분 색칠 + 기준 (2026-12-10). 원장대조_YYYY.txt(수정 전 원장) 기준.
import re, os, json, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = r"C:\Users\admin\Desktop\케이엔태경이엔씨_건설중인자산_토지건물구분_20261210.xlsx"
CUT = "20260206"
# 구분: (색, 기준, 처리)
CLS = {
    "토지-매입대금": ("C6EFCE", "녹촌리 254-1·255 토지 매입 대금", "전표1(2026-02-06) 차변 토지"),
    "토지-취득부대비용": ("C6EFCE", "소유권이전 취득세·교육세·농특세·채권·등기수수료·인지대·부동산거래신고 등 토지 취득에 직접 든 비용", "전표1 차변 토지"),
    "토지-토목설계": ("C6EFCE", "토지 토목설계용역비(녹촌리 254-1) — 토지 조성 비용(사용자 지시 2026-12-10)", "전표1 차변 토지(건물에서 옮김)"),
    "토지-점용허가": ("C6EFCE", "녹촌리 254-1 점용허가설계용역비 — 부지 진입(도로 연결) 관련 비용, 토목설계와 같은 업체·필지(사용자 지시 2026-12-10)", "전표1 차변 토지(건물에서 옮김)"),
    "토지-경계측량": ("C6EFCE", "토지 취득(2024-02·03 소유권이전) 직후 경계복원측량 — 토지 취득 부대비용(사용자 지시 2026-12-10)", "전표1 차변 토지(건물에서 옮김)"),
    "토지-재평가": ("A9D08E", "토지 감정평가·재평가 증가분(상대 계정 재평가잉여금)", "전표1 차변 토지"),
    "건물-공사비": ("BDD7EE", "사용승인(2026-02-06) 전 녹촌리 근린생활시설 공사·설계·인건비·장비·전기 등", "전표1 차변 건물"),
    "건물-차입원가": ("9BC2E6", "사용승인 전 대출이자 — 준공일까지 자본화(법인세법 시행령 52조②⑥)", "전표1 차변 건물"),
    "건물-적요오기": ("DDEBF7", "적요 '양덕원리 인건비'이나 현장 코드 녹촌리 — 녹촌리 원가(사용자 확인)", "전표1 차변 건물(금액 더함)"),
    "이자비용": ("F8CBAD", "사용승인 뒤 대출이자 — 준공 후 이자는 손금(시행령 52조⑤)", "원래 줄 계정 21400→93100"),
    "전력비": ("FFE699", "사용승인 뒤 전기요금 — 건물 사용 중 비용", "매입매출 분개 21400→81600"),
    "건물-잔금": ("8EA9DB", "사용승인 뒤 받은 공사대금 세금계산서(작성일 7/20) — 신축 공사 잔금이라 건물 취득원가", "매입매출 분개 21400→20200"),
}
# 건물-공사비 줄 검토 의견 (2026-12-10, 짐작 포함 — 사람이 정하기 전까지 구분은 그대로)
REVIEW = [
    ("경계복원", "2024", "토지 후보: 토지 취득(2024-02·03 소유권이전) 직후 경계측량 — 토지 취득 부대비용 성격(짐작)"),
    ("경계복원", "2025", "건물 유지 무난: 착공 중 건물 위치 확인용 측량으로 보임(짐작). 토지로 봐도 무리는 없음"),
    ("보강토옹벽", "", "건물 유지(사용자 판단 2026-12-10)"),
    ("인허가보증보험", "", "확인 필요: 개발행위(형질변경) 원상복구 이행보증이면 토지 쪽(짐작). 증권 보험목적 확인"),
    ("제일건설기계", "", "확인 필요: 장비 용도가 부지 정지(토공)면 토지, 기초 터파기면 건물"),
    ("운반비", "", "확인 필요: 토사 반출 등 부지 조성이면 토지, 자재 운반이면 건물"),
    ("인건비", "20251001", "확인 필요: 적요·현장 코드에 현장 표시 없음 — 같은 전표 김명보는 녹촌리(사용자 확인), 같은 현장이면 건물 유지"),
    ("사업소득 등 지급", "", "확인 필요: 적요·현장 코드에 현장 표시 없음 — 녹촌리 몫인지 확인"),
    ("송유용_인건비", "", "확인 필요: 적요에 현장 표시 없음(2024, 착공 무렵) — 녹촌리 몫이면 건물 유지"),
]
def review(dt, rm, tr):
    if tr == "김명보": return "건물 유지: 김명보 인건비는 녹촌리 현장(사용자 확인 2026-12-10)"
    for key, when, note in REVIEW:
        if (key in rm or key in str(tr)) and dt.startswith(when):
            # 확인 필요 9줄은 모두 녹촌리 현장(사용자 확인 2026-12-10) → 건물 유지
            return "건물 유지: 녹촌리 현장(사용자 확인 2026-12-10). 처음 의견 — " + note if note.startswith("확인 필요") else note
    return "건물 유지: 신축공사 설계·자재·공사·전기·인허가 등 건물 원가"
LAND_BUY = re.compile(r"^녹촌리 254-1$|녹촌리 255 외")
LAND_ADD = re.compile(r"소유권이전|부동산거래")
LAND_REV = re.compile(r"재평가|감정평가")


def classify(dt, rm):
    if dt > CUT:
        return "이자비용" if rm.startswith("대출") else ("전력비" if "전기요금" in rm else ("건물-잔금" if "공사대금" in rm else "?"))
    if LAND_BUY.search(rm): return "토지-매입대금"
    if LAND_REV.search(rm): return "토지-재평가"
    if "토목설계용역비" in rm: return "토지-토목설계"
    if "경계복원" in rm and dt.startswith("2024"): return "토지-경계측량"
    if "점용허가설계용역비" in rm: return "토지-점용허가"
    if LAND_ADD.search(rm): return "토지-취득부대비용"
    if rm.startswith("대출"): return "건물-차입원가"
    if "양덕원" in rm: return "건물-적요오기"
    return "건물-공사비"


wb = openpyxl.Workbook(); ws = wb.active; ws.title = "원장 줄별 구분"
ws.append(["연도", "일자", "전표번호", "전표", "차변", "대변", "거래처", "적요", "품명", "구분", "구분 기준", "처리", "검토 의견(건물-공사비)"])
tot = {}
for y in (2024, 2025, 2026):
    for l in open(os.path.join(HERE, f"원장대조_{y}.txt"), encoding="utf-8"):
        if l.startswith(("합", "전기이월")): continue
        h, tr, rm, gd = l.rstrip("\n").split(" | ")
        dt, no, kind, ch, da = h.split()
        ch, da = int(ch[1:]), int(da[1:])
        c = classify(dt, rm)
        tot[c] = tot.get(c, 0) + ch - da
        ws.append([y, f"{dt[:4]}-{dt[4:6]}-{dt[6:]}", int(no), kind, ch, da, tr, rm, gd.replace("품명 ", "").replace("None", ""), c, CLS[c][1], CLS[c][2], review(dt, rm, tr) if c == "건물-공사비" else ""])
        if c == "건물-공사비" and not ws.cell(ws.max_row, 13).value.startswith("건물 유지"): ws.cell(ws.max_row, 13).font = Font(bold=True, color="C00000")
        fill = PatternFill("solid", fgColor=CLS[c][0])
        for cell in ws[ws.max_row]: cell.fill = fill
ws.append([])
order = list(CLS)
ws.append(["구분별 합계"]); ws[ws.max_row][0].font = Font(bold=True)
for k in order:
    if k in tot:
        ws.append(["", "", "", "", tot[k], "", "", "", "", k, CLS[k][1], CLS[k][2]])
        for cell in ws[ws.max_row][4:10]: cell.fill = PatternFill("solid", fgColor=CLS[k][0])
land = sum(v for k, v in tot.items() if k.startswith("토지")); bld1 = sum(v for k, v in tot.items() if k in ("건물-공사비", "건물-차입원가", "건물-적요오기"))
ws.append(["", "", "", "", land, "", "", "", "", "토지 합 = 전표1 토지"])
ws.append(["", "", "", "", bld1, "", "", "", "", "건물 합 = 전표1 건물"])
ws.append(["", "", "", "", sum(tot.values()), "", "", "", "", "전체 = 2026 시산표 건설중인자산 잔액(수정 전)"])
for r in ws.iter_rows(min_row=2):
    for i in (4, 5):
        if isinstance(r[i].value, int): r[i].number_format = "#,##0"
for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9")
for col, w in zip("ABCDEFGHIJKLM", (6, 11, 8, 8, 15, 12, 22, 34, 22, 15, 60, 28, 70)): ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"

# 입력표(전표1·2) 시트를 맨 앞에 합침 (사용자 지시 2026-12-10: 입력표 엑셀과 구분 엑셀 하나로)
from copy import copy
src = openpyxl.load_workbook(os.path.join(HERE, "케이엔태경이엔씨_대체전표_입력표_20261210.xlsx"))["입력표"]
ip = wb.create_sheet("입력표", 0)
for row in src.iter_rows():
    for cel in row:
        d = ip.cell(cel.row, cel.column, cel.value)
        if cel.has_style: d.font, d.fill, d.number_format, d.alignment = copy(cel.font), copy(cel.fill), cel.number_format, copy(cel.alignment)
for k, dim in src.column_dimensions.items(): ip.column_dimensions[k].width = dim.width
yr = wb.create_sheet("연도별 구분값", 2)
big = lambda k: "토지" if k.startswith("토지") else ("건물" if k.startswith("건물") else k)
cols = ["토지", "건물", "이자비용", "전력비"]
yr.append(["연도"] + cols + ["합계", "참고: 건물 중 직접 매입(건설중인자산 안 거침)", "참고: 건설중인자산에서 넘어간 금액"])
by = {}
for r in ws.iter_rows(min_row=2, values_only=True):
    if isinstance(r[0], int): by.setdefault(r[0], {}).setdefault(big(r[9]), 0); by[r[0]][big(r[9])] += r[4] - r[5]
cip = {y: sum(v.values()) for y, v in by.items()}
# 건물 칸 = 시산표 건물(사용자 2026-12-11): 2026 건물 원장 중 02-06 대체·07-20 잔금(이미 건물 칸에 있음)을 뺀 줄 = 처음부터 건물로 잡은 매입(3/17 바닥재 포함)을 더함
_nn = lambda v: int(float(v or 0))
direct = {2026: sum(_nn(r.get("mn_bungae_cha")) - _nn(r.get("mn_bungae_dae")) for r in json.load(open(os.path.join(HERE, "원장_202_2026_시산표대조.json"), encoding="utf-8"))["202"]
                    if r.get("da_date") and r["da_date"] not in ("02-06", "07-20"))}
for y, v in direct.items(): by.setdefault(y, {}); by[y]["건물"] = by[y].get("건물", 0) + v
for y in sorted(by): yr.append([y] + [by[y].get(k, 0) for k in cols] + [sum(by[y].get(k, 0) for k in cols), direct.get(y, 0), cip.get(y, 0)])
yr.append(["합계"] + [sum(by[y].get(k, 0) for y in by) for k in cols] + [sum(sum(by[y].get(k, 0) for k in cols) for y in by), sum(direct.values()), sum(cip.values())])
yr.append([])
yr.append(["※ 토지·건물 합계 = 2026.12.11 합계잔액시산표 토지·건물 잔액과 같음."])
yr.append(["※ 2026 건물 = 건설중인자산에서 넘어간 금액(전표1 + 7/20 공사 잔금) + 처음부터 건물로 잡은 매입(3/17 미래하우징 바닥재 포함, 줄은 '시산표 대조' 시트)."])
yr.append(["※ 이자비용·전력비 = 사용승인(2026-02-06) 뒤 비용으로 바꾼 줄. 맨 오른쪽 칸 합계 = 건설중인자산 원장 잔액(수정 전)."])
fills = {"토지": "C6EFCE", "건물": "BDD7EE", "이자비용": "F8CBAD", "전력비": "FFE699"}
last = yr.max_row - 4
for i, k in enumerate(cols, start=2):
    for row in yr.iter_rows(min_row=1, max_row=last, min_col=i, max_col=i):
        for cel in row: cel.fill = PatternFill("solid", fgColor=fills[k])
for i in (7, 8):
    for row in yr.iter_rows(min_row=1, max_row=last, min_col=i, max_col=i):
        for cel in row: cel.fill = PatternFill("solid", fgColor="F2F2F2"); cel.font = Font(color="595959")
for row in yr.iter_rows(min_row=2, max_row=last):
    for cel in row:
        if isinstance(cel.value, int): cel.number_format = "#,##0"
for c in yr[1]: c.font = Font(bold=True)
for c in yr[last]: c.font = Font(bold=True)
for col, w in zip("ABCDEFGH", (8, 18, 18, 14, 12, 18, 26, 26)): yr.column_dimensions[col].width = w


# 시산표 대조 (사용자 2026-12-11: 합잔과 엑셀 값이 다름) — 토지·건물 시산표 잔액 = 대체분 + 2026 건물 직접 매입(건설중인자산을 안 거친 줄)
TB = {"토지": 5602772550, "건물": 1152965066}   # 위하고 합계잔액시산표 2026.12.11 화면 차변 잔액
B = [r for r in json.load(open(os.path.join(HERE, "원장_202_2026_시산표대조.json"), encoding="utf-8"))["202"] if r.get("da_date")]
nn = lambda v: int(float(v or 0))
tb = wb.create_sheet("시산표 대조", 3)
tb.append(["계정", "구성", "일자", "전표", "거래처", "적요", "금액"])
e1 = {r[4]: r[5] for r in ip.iter_rows(min_row=2, values_only=True) if r[0] == "전표1"}
tb.append(["토지", "전표1 건설중인자산 대체(2026-02-06)", "2026-02-06", 8, "", "", e1["토지"]])
tb.append(["토지", "합계", "", "", "", "", e1["토지"]]); tb.append(["토지", "시산표 잔액", "", "", "", "", TB["토지"]]); tb.append(["토지", "차이", "", "", "", "", e1["토지"] - TB["토지"]])
tb.append([])
bs = 0
for r in B:
    v = nn(r.get("mn_bungae_cha")) - nn(r.get("mn_bungae_dae")); bs += v
    kind = "전표1 건설중인자산 대체" if r["da_date"] == "02-06" else ("건설중인자산에서 고친 줄(공사 잔금)" if r["da_date"] == "07-20" else ("매입매출 분개 고침(원재료→건물)" if r["da_date"] == "03-17" else "2026 건물 직접 매입(건설중인자산 안 거침)"))
    tb.append(["건물", kind, "2026-" + r["da_date"], int(r["no_acct"]), r.get("nm_trade"), r.get("nm_remark"), v])
tb.append(["건물", "합계(건물 원장)", "", "", "", "", bs]); tb.append(["건물", "시산표 잔액", "", "", "", "", TB["건물"]]); tb.append(["건물", "차이", "", "", "", "", bs - TB["건물"]])
for row in tb.iter_rows(min_row=2):
    if isinstance(row[6].value, int): row[6].number_format = "#,##0"
    if row[1].value and row[1].value.startswith("2026 건물 직접"): [setattr(x, "fill", PatternFill("solid", fgColor="FFF2CC")) for x in row]
    if row[1].value in ("합계", "합계(건물 원장)", "시산표 잔액", "차이"): row[1].font = Font(bold=True); row[6].font = Font(bold=True)
for c in tb[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9")
for col, w in zip("ABCDEFG", (8, 40, 12, 8, 26, 50, 16)): tb.column_dimensions[col].width = w

g = wb.create_sheet("구분 기준")
g.append(["색", "구분", "기준", "처리"])
for k in order:
    g.append(["", k, CLS[k][1], CLS[k][2]]); g[g.max_row][0].fill = PatternFill("solid", fgColor=CLS[k][0])
g.append([])
for t in ["기준일: 건축물대장 사용승인일 2026-02-06 (사람 확인). 이 날까지 쌓인 금액은 토지·건물로 대체, 뒤 금액은 성격대로 비용·건물.",
          "토지 판정은 적요 글자: 소유권이전·부동산거래신고 → 취득부대비용 / 재평가·감정평가 → 재평가 / '녹촌리 254-1'·'녹촌리 255 외' → 매입대금 / 토목설계용역비 → 토목설계 / 점용허가설계용역비 → 점용허가 / 2024 경계복원측량 → 경계측량(사용자 지시). 나머지는 건물.",
          "양덕원(홍천)은 도급 현장이라 원칙상 무관하지만, 장부 현장 코드가 녹촌리인 2025-11-01 줄은 적요 오기로 보고 건물에 넣음(사람 확인).",
          "2024·2025년 전표는 고치지 않음(마감). 고친 것은 모두 2026년 전표.",
          "자료: 위하고 계정별원장(SABK0107) 21400, 2024~2026 각 기수, 수정 전에 읽은 것(debug_explore\\케이엔태경이엔씨_투자금\\원장_214_YYYY.json)."]:
    g.append(["", t]); g[g.max_row][1].alignment = Alignment(wrap_text=False)
for c in g[1]: c.font = Font(bold=True)
for col, w in zip("ABCD", (6, 18, 90, 30)): g.column_dimensions[col].width = w
wb.save(OUT)

# 저장 뒤 재검사: 구분 합이 입력표 전표1 토지·건물, 시산표 잔액과 같은지
e = {r[4]: r[5] for r in openpyxl.load_workbook(os.path.join(HERE, "케이엔태경이엔씨_대체전표_입력표_20261210.xlsx"))["입력표"].iter_rows(min_row=2, values_only=True) if r[0] == "전표1"}
assert [r for r in openpyxl.load_workbook(OUT)["입력표"].iter_rows(values_only=True)] == [r for r in src.iter_rows(values_only=True)], "합친 입력표 다름"
rs = list(openpyxl.load_workbook(OUT)["원장 줄별 구분"].iter_rows(min_row=2, values_only=True))
lines = [r for r in rs if isinstance(r[0], int)]
assert "?" not in {r[9] for r in lines}, "구분 못 한 줄 있음"
assert sum(r[4] - r[5] for r in lines if r[9].startswith("토지")) == e["토지"], "토지 합 다름"
assert sum(r[4] - r[5] for r in lines if r[9] in ("건물-공사비", "건물-차입원가", "건물-적요오기")) == e["건물"], "건물 합 다름"
assert sum(r[4] - r[5] for r in lines) == 6670204988, "전체 합 다름"
yy = list(openpyxl.load_workbook(OUT)["연도별 구분값"].iter_rows(min_row=2, values_only=True))
_t = [r for r in yy if r[0] == "합계"][0]
assert _t[1] == 5602772550 and _t[2] == 1152965066 and _t[7] == 6670204988, "연도별 토지·건물 ≠ 시산표 또는 건설중 합 다름"
tl = [r for r in yy if r[0] == "합계"][0]
assert tl[1] == e["토지"], "연도별 토지 다름"
for r in yy:
    if isinstance(r[0], int): print("  ", r[0], ["%s %d자리" % (k, len(str(abs(v)))) if v else k + " 0" for k, v in zip(["토지", "건물", "이자비용", "전력비"], r[1:5])])
print("저장", OUT, "줄", len(lines), {k: sum(1 for r in lines if r[9] == k) for k in order})
rv = [r[12] for r in lines if r[9] == "건물-공사비"]
print("검토 의견:", {k: sum(1 for x in rv if x.startswith(k)) for k in ("건물 유지", "토지 후보", "확인 필요")})
t = list(openpyxl.load_workbook(OUT)["시산표 대조"].iter_rows(min_row=2, values_only=True))
assert [r[6] for r in t if r[1] == "차이"] == [0, 0], "시산표 대조 차이 있음"
print("시산표 대조: 토지·건물 차이 0, 건물 직접 매입", sum(1 for r in t if r[1] and r[1].startswith("2026 건물 직접")), "줄")
print("재검사: 토지·건물 합 = 전표1, 전체 = 시산표 잔액 — 통과")
