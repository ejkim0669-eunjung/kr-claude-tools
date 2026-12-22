# 아이러브안과 2026 세금과공과(81700) 안분 미리보기(읽기만) — 2026-12-20
# 규칙 = 2025 원장(원장_817.json·원장_338.json, 사용자 확인 전):
#   신사동 609-4 건물분(7월) 817 = 합 × 546.61/714.65 버림, 토지분(9월) 817 = 합 × 546.61/887.69 버림, 나머지 33800 인출금(거래처 아이러브아트센터)
#   주택분 재산세·주민세 개인분·지방소득세 종합소득분·종부세 = 전부 33800 / 자동차세·등록면허세·사업소분 주민세 = 817 그대로
import sys, os, json, math, collections, openpyxl
from openpyxl.styles import PatternFill, Font
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cert_2026 import CERT
from cert_songdo import CERT_SONGDO
from cert_yangpyeong import CERT_YP
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "아이러브 안과 추가자료", "아이러브안과_세금과공과_안분_미리보기_20261220_5.xlsx")
R_BLD, R_LAND = 546.61 / 714.65, 546.61 / 887.69
RULE = {   # 증명서 묶음 → (할 일, 817 비율, 2025 근거)
    "건물 609-4": ("나눔", R_BLD, "2025-07-31 #13 '신사동 609-4 (546.61/714.65)' 817 + 나머지 338"),
    "토지 609-4": ("나눔", R_LAND, "2025-09-30 #21 '신사동 609-4 (546.61/887.69)' 817 + 나머지 338"),
    "주택 609-4 7월": ("인출금으로", 0, "2025-07-31 #14 '서울재산세(주택)' 338"),
    "주택 609-4 9월": ("인출금으로", 0, "2025-07-31 #14 '서울재산세(주택)' 338"),
    "주민세 개인분": ("인출금으로", 0, "2025-09-01 #5 '지방세일괄납부 개인균등' 338"),
    "종합소득분 2025(2)": ("인출금으로", 0, "2025-09-01 #11 '지방소득세(종합소득)' 338"),
    "주민세 사업소분": ("그대로", 1, "2025-09-01 #6 '사업소분 주민세' 817"),
    "자동차 129거2210": ("그대로", 1, "2025-01-31 #20·21 자동차세 817"),
    "자동차 129거2210 수시": ("그대로", 1, "2025-01-31 #20·21 자동차세 817"),
    "자동차 36두3756": ("그대로", 1, "2025-01-31 #21 자동차세 36두3756 817"),
    "등록면허세": ("그대로", 1, "2025-04-29 #1 등록면허세 817"),
    "송도 C1818 건물": ("인출금으로", 0, "2025-07-31 #12 '송도재산세(건축)' 338 — 연수구 과세증명 2026-12-20"),
    "양평 주택": ("인출금으로", 0, "2025-07-31 #21 '양평재산세(주택)' 338 — 양평군 과세증명 2026-12-20"),
    "양평 토지": ("인출금으로", 0, "2025-07-31 #21 '양평재산세(주택)' 338 — 양평군 과세증명 2026-12-20"),
    "송도 C1818 토지": ("인출금으로", 0, "2025-07-31 #12 '송도재산세(건축)' 338 — 연수구 과세증명 2026-12-20"),
}
USER_338 = {("20260929", "00014"), ("20260929", "00017"), ("20260929", "00018")}   # 사용자 결정 2026-12-20
v = lambda x: int(float(x.get("mn_bungae_cha") or 0)) - int(float(x.get("mn_bungae_dae") or 0))
led = [x for x in json.load(open(os.path.join(HERE, "원장_817.json"), encoding="utf-8"))["2026"]
       if x.get("da_date") and "건강보험" not in str(x.get("nm_remark"))]
grp = collections.defaultdict(int)
for g, _, a, dt in CERT + CERT_SONGDO + CERT_YP: grp[(g, dt)] += a
rows = []
for x in led:
    amt, rm = v(x), str(x.get("nm_remark") or "").strip()
    hit = [g for (g, dt), s in grp.items() if s == amt]
    if "종합부동산" in rm:
        hit, act, r, why = ["(국세) 종합부동산세"], "인출금으로", 0, "2025-12-15 #5 '종부세, 농어촌특별세' 338"
    elif "연체금" in rm:
        hit, act, r, why = ["(건강보험 연체금)"], "그대로", 1, "예수금 분개 때 넣은 줄 — 손대지 않음"
    elif "자동차세" in rm and amt < 0:   # 증명서엔 부과만 나옴 — 음수 = 환급으로 봄(짐작), 817 에서 빼는 그대로 둠
        hit, act, r, why = ["(자동차세 환급, 음수)"], "그대로", 1, "2025 자동차세 817 — 환급도 같은 계정"
    elif hit and hit[0] in RULE:
        act, r, why = RULE[hit[0]]
    elif (x["da_date_all"][:8], x["no_acct"]) in USER_338:
        hit, act, r, why = ["(증명서 없음)"], "인출금으로", 0, "사용자 결정 2026-12-20: 증명서에 없는 9/29 3줄도 인출금"
    else:
        act, r, why = "확인필요", None, "원장님 강남구·연수구(송도)·양평군 과세증명서에 같은 금액 없음 — 이사님·다른 지역(송도·양평 등) 세금인지 확인 필요"
    keep = amt if r == 1 else 0 if r == 0 else math.floor(amt * r) if r else None
    rows.append([x["da_date_all"][:8], int(x["no_acct"]), rm, " / ".join(hit) or "-", amt, act,
                 keep, (amt - keep) if keep is not None else None, why])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "안분 미리보기"
ws.append(["안내: 2026 세금과공과(81700) 줄을 2025 처리 방식대로 나눈 미리보기. 위하고는 아직 안 고침. 나눔=817 안과 몫+33800 인출금 나머지(거래처 아이러브아트센터)."])
ws.append(["일자", "전표", "적요", "과세증명서 항목", "지금 817 금액", "할 일", "817 남길 금액", "33800 인출금으로", "2025 근거"])
for r in rows: ws.append(r)
n = len(rows) + 2
ws.append(["합계", "", "", "", f"=SUM(E3:E{n})", "", f"=SUM(G3:G{n})", f"=SUM(H3:H{n})", ""])
fill = {"나눔": "FFF2CC", "인출금으로": "DDEBF7", "확인필요": "F8CBAD"}
for i in range(3, n + 1):
    c = fill.get(ws.cell(i, 6).value)
    if c:
        for j in range(1, 10): ws.cell(i, j).fill = PatternFill("solid", fgColor=c)
    for j in (5, 7, 8): ws.cell(i, j).number_format = "#,##0"
for j in (5, 7, 8): ws.cell(n + 1, j).number_format = "#,##0"
ws.cell(1, 1).font = Font(bold=True); [setattr(ws.cell(2, j), "font", Font(bold=True)) for j in range(1, 10)]
for col, w in zip("ABCDEFGHI", (10, 6, 28, 26, 14, 11, 14, 16, 70)): ws.column_dimensions[col].width = w
ws.freeze_panes = "A3"; ws.auto_filter.ref = f"A2:I{n}"
wb.save(OUT)
# 재검사: 저장본 다시 열어 줄 수·금액이 원장과 같은지, 나눈 줄은 817+338 = 원래 금액인지
chk = list(openpyxl.load_workbook(OUT).active.iter_rows(min_row=3, max_row=n, values_only=True))
assert len(chk) == len(led) and [c[4] for c in chk] == [v(x) for x in led]
assert all(c[6] + c[7] == c[4] for c in chk if c[6] is not None)
print("저장:", OUT); print("줄", len(chk), collections.Counter(c[5] for c in chk))
