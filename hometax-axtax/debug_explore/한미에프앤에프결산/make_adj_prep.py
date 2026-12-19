# -*- coding: utf-8 -*-
"""엑셀만: 한미에프앤에프 2026 결산 세무조정 준비상황 → 바탕화면 한미에프앤에프_세무조정_준비상황_YYYYMMDD.xlsx
자료: tb_2026.json(read_tb.py 합계잔액시산표) · fa_2026.json(고정자산대장) · ledger_pl_2026.json(손익 원장)
      + 2025 세무조정계산서 소득금액조정합계표(26쪽, 눈으로 옮김 ADJ_2025)."""
import sys, os, json, re, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import outdir
OUT = outdir.out("adj", f"한미에프앤에프_세무조정_준비상황_{datetime.date.today():%Y%m%d}.xlsx")
SRC25 = r"바탕화면\2. 거래처 인수인계\강차장 자료\한미에프앤에프\2025\법인"

# 2025 소득금액조정합계표 (세무조정계산서 PDF 26쪽, 눈으로 옮김)
ADJ_2025 = [("익금산입·손금불산입", "법인세등", 92146520, "기타사외유출"),
            ("익금산입·손금불산입", "접대비(기업업무추진비)", 500000, "기타사외유출"),
            ("익금산입·손금불산입", "세금과공과금", 402000, "기타사외유출"),
            ("익금산입·손금불산입", "감가상각비(66무7033)", 3473998, "유보"),
            ("익금산입·손금불산입", "감가상각비(210서6758)", 25364781, "유보"),
            ("익금산입·손금불산입", "업무용승용차양도자산처분손실", 4736959, "기타사외유출"),
            ("손금산입·익금불산입", "감가상각비(08고5975)", 8000000, "유보"),
            ("손금산입·익금불산입", "감가상각비(66무7033)", 7895450, "유보")]
assert sum(a[2] for a in ADJ_2025 if a[0].startswith("익금")) == 126624258   # PDF 합계
assert sum(a[2] for a in ADJ_2025 if a[0].startswith("손금")) == 15895450

tb = {r["cd_acctit"][:3]: r for r in json.load(open(os.path.join(HERE, "tb_2026.json"), encoding="utf-8"))["main_rows"] if r.get("cd_acctit")}
def bal(c):   # 차변잔액 − 대변잔액 (없는 계정 0)
    r = tb.get(c); return 0 if not r else round(float(r.get("llp") or 0) - float(r.get("rrp") or 0))
def has(c): return c in tb and bal(c) != 0
L = json.load(open(os.path.join(HERE, "ledger_pl_2026.json"), encoding="utf-8"))
real = lambda c: [r for r in L[c + "00"]["rows"] if r.get("da_date") and "계 ]" not in (r.get("nm_remark") or "")]
fa = json.load(open(os.path.join(HERE, "fa_2026.json"), encoding="utf-8"))["rows"]
cars = [r["nm_fixast"] for r in fa if str(r["cd_acctit"]).startswith("208") and "지게차" not in r["nm_fixast"]]

sales = -(bal("404") + bal("411"))
ent = bal("813"); ent_lim = 36000000 + min(sales, 10_000_000_000) * 0.003 + max(sales - 10_000_000_000, 0) * 0.002
gyeongjo = [r for r in real("813") if re.search("경조|조의|부의|축의", r.get("nm_remark") or "")]
fine = [r for r in real("960") if "경찰청" in (r.get("nm_remark") or "")]
fine_amt = sum(float(r.get("mn_bungae_cha") or 0) for r in fine)
ar, allow = bal("108"), -bal("109")
inv = sum(bal(c) for c in ("150", "153", "162", "168"))
N = int(sys.argv[1]) if len(sys.argv) > 1 else 11   # 결산 끝 달
D = f"시산표 {datetime.date.today()} 조회 누계"
# 원재료·부재료 구분 = 오늘 mat_compare.py 결과 엑셀에서 읽음(글자로 박지 않음)
_mc = load_workbook(outdir.last()["mat"])   # 이번에 mat_compare.py 가 쓴 파일
_s3, _s2 = _mc["확인할 줄"], _mc["거래처 비교"]
_cnt = {}
for _r in range(2, _s3.max_row + 1): _cnt[_s3.cell(_r, 7).value] = _cnt.get(_s3.cell(_r, 7).value, 0) + 1
MAT = {"n": _s3.max_row - 1, "cnt": _cnt,
       "b25": sum(1 for _r in range(2, _s2.max_row + 1) if (_s2.cell(_r, 3).value or 0) > 0),
       "b26": sum(1 for _r in range(2, _s2.max_row + 1) if (_s2.cell(_r, 5).value or 0) > 0)}
PL_DAY = datetime.date.fromtimestamp(os.path.getmtime(os.path.join(HERE, "ledger_pl_2026.json")))   # 손익 원장(과태료·경조사비) 읽은 날

# (항목, 근거, 2025 조정, 2026 장부 현황, 값, 상태, 할 일·필요 자료)
ROWS = [
 ("결산 감가상각", "법인세법 23조(결산조정)", "08고5975·66무7033 유보 추인", f"결산자료입력 {N}월까지 반영(바탕화면 '{N}월 귀속 결산자료입력_오늘') — 건물 판관, 구축물·생산설비 제조", None, "준비됨",
  "12월 결산 때 연 상각비로 다시 계상. 상각범위액 시부인(정률·정액) — 2025 미상각분감가상각계산 엑셀 본보기"),
 ("업무용승용차", "법인세법 27조의2", "210서6758 상각한도초과 유보, 66무7033 처분손실 유출",
  f"대장 승용차 {len(cars)}대: " + ", ".join(cars) + " / 차량유지비(제조+판관)", bal("522") + bal("822"), "자료 요청",
  "2026 업무전용자동차보험 증권·운행기록부, 감가상각 연 800만 한도(파나메라), 렉서스 유보 잔액 추인 확인. '201서6758 스케줄표'(인수인계 자료) 차량은 대장에 없음 — 렌트·리스인지 확인"),
 ("기업업무추진비", "법인세법 25조", "500,000 손금불산입(유출)", f"813 누계 / 한도(중소 3,600만 + 수입금액×0.3%, 수입금액={D})", ent, "확인 필요" if ent > ent_lim * 0.8 else "준비됨",
  f"한도 계산값 {round(ent_lim):,} (중소기업 가정·짐작). 경조사비 {len(gyeongjo)}건 중 20만원 초과 {sum(1 for r in gyeongjo if float(r.get('mn_bungae_cha') or 0) > 200000)}건(초과분 손금불산입), 3만원 초과 적격증빙 확인"),
 ("세금과공과·과태료", "법인세법 21조", "402,000 손금불산입(유출)", f"잡손실 '경찰청' {len(fine)}건 — 과태료로 보임(짐작)", round(fine_amt), "확인 필요",
  "과태료·가산세면 손금불산입. 세금납부 대조 '없음' 4건(바탕화면 _세금납부_위하고대조) 전표 정리 후 세금과공과명세서"),
 ("법인세등", "법인세법 21조", "92,146,520 손금불산입", "998 법인세등(중간예납 등) / 136 선납세금", bal("998"), "준비됨",
  "연말 법인세 추산 계상 뒤 전액 손금불산입. 선납세금 = 중간예납 + 이자 원천징수 대조"),
 ("대손충당금", "법인세법 34조", "조정 없음(명세서 작성)", f"108 외상매출금 대비 109 대손충당금 잔액 / 1% 한도 {round(ar*0.01):,}", allow, "확인 필요" if allow > ar * 0.01 else "준비됨",
  "기말 채권 잔액 확정 뒤 보충 설정(결산조정), 대손실적률 계산"),
 ("재고자산", "법인세법 42조", "재고자산평가조정명세서 작성", "제품·원재료·부재료·미착품 장부 잔액(기초와 같음)", inv, "자료 요청",
  "2026 연말 재고현황(2025 '25년 연말 재고현황(세무사)-확정' 양식) 받아 기말재고 반영"),
 ("원재료·부재료 구분", "법인세법 42조(재고)", "-", f"부재료 거래처 {MAT['b25']}→{MAT['b26']}곳 (바탕화면 _원재료_부재료_2025비교)", bal("162"),
  "확인 필요" if MAT["n"] else "준비됨",
  ("확인할 줄 " + ", ".join(f"{k} {v}줄" for k, v in MAT["cnt"].items()) + " — 회사에 품목 용도 물은 뒤 고치기") if MAT["n"] else "확인할 줄 없음"),
 ("선급비용", "법인세법 40조", "선급비용명세서 작성", "133 선급비용 잔액", bal("133"), "자료 요청",
  "2026 화재·자동차 보험증권으로 미경과분 계산(2025 '법인결산-보험증권' 폴더처럼)"),
 ("차입금·이자비용", "법인세법 28조", "조정 없음", "293 장기차입금 + 257 주임종단기차입금 / 931 이자비용", bal("931"), "자료 요청",
  "신한은행 대출현황·이자상환내역 2026, 12월 미지급이자(262) 기간경과분"),
 ("가지급금 인정이자", "법인세법 52조·28조", "해당 없음", "시산표에 가지급금(134) 계정 없음", bal("134"), "해당 없음(시산표 기준)",
  "대표 관련 미수금(120)·선급금(131) 성격만 한 번 더 보기"),
 ("이자수익 원천징수", "법인세법 73조", "원천납부세액명세서", "901 이자수익", -bal("901"), "자료 요청", "신한은행 이자소득(원천징수) 2026 자료"),
 ("임대료·간주임대료", "부가세법 29조", "-", "411 임대료수입 / 294 임대보증금, 간주임대료 부가세 817 처리됨", -bal("411"), "준비됨", "부동산임대 주업 아님 → 법인세 간주임대료 대상 아닌지 확인(짐작)"),
 ("퇴직급여", "법인세법 33조", "조정 없음", "806 퇴직급여 비용, 퇴직급여충당부채 계정 없음", bal("806"), "확인 필요", "퇴직연금(DC/DB) 가입 여부·연말 추계액 필요한지"),
 ("통합고용세액공제", "조특법 29조의8", "2025 공제(상시근로자 명세서)", "2026 상시근로자 수", None, "자료 요청",
  "2026 사원등록(입·퇴사), 2025 대비 인원 증감 → 공제·사후관리 추가납부"),
 ("세액감면·최저한세", "조특법 7조 등", "세액감면신청서·최저한세 작성", "-", None, "확인 필요", "2025 감면 종류 그대로인지(업종·소재지), 중소기업기준검토표"),
 ("주식등변동상황명세서", "법인세법 119조", "2025 제출", "-", None, "확인 필요", "2026 주식 변동 있는지 회사에 묻기"),
 ("지출증명서류 수취", "법인세법 116조", "검토서식 작성", "카드·현금영수증 대조(세금대조 폴더)", None, "확인 필요", "3만원 초과 영수증만 있는 지출"),
 ("장부 정리 남은 것", "-", "-", "계정구분점검(12-17)·수정정리 후보", None, "확인 필요", "바탕화면 _계정구분점검·_수정정리 엑셀의 '우선 1' 고침 끝났는지"),
]
assert all(r[5] for r in ROWS) and len({r[0] for r in ROWS}) == len(ROWS)

wb = Workbook(); ws = wb.active; ws.title = "준비상황"
thin = Side(style="thin", color="999999"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
COLOR = {"준비됨": "E2EFDA", "자료 요청": "FCE4D6", "확인 필요": "FFF2CC"}
ws.append(["(주)한미에프앤에프 2026 결산 세무조정 준비상황", None, None, None, None, None, None, None])
ws.append([f"작성 {datetime.date.today()} · 장부 = {D}(12월 진행 중) · 2025 조정 = 세무조정계산서 26쪽 · 판정 중 '짐작' 표시는 확인 전 · 손익 원장(과태료·경조사비) = {PL_DAY} 읽음"])
ws.append(["번호", "항목", "근거", "2025 세무조정", "2026 장부 현황", "금액", "준비상황", "할 일·필요 자료"])
for i, r in enumerate(ROWS, 1):
    ws.append([i, r[0], r[1], r[2], r[3], r[4], r[5], r[6]])
    st = ws.cell(ws.max_row, 7)
    if r[5] in COLOR: st.fill = PatternFill("solid", fgColor=COLOR[r[5]])
ws["A1"].font = Font(bold=True, size=14)
for c in ws[3]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
for row in ws.iter_rows(min_row=3):
    for c in row: c.border = box; c.alignment = Alignment(wrap_text=True, vertical="top")
for col, w in zip("ABCDEFGH", (5, 16, 16, 24, 40, 15, 12, 55)): ws.column_dimensions[col].width = w
for row in ws.iter_rows(min_row=4, min_col=6, max_col=6):
    row[0].number_format = "#,##0"
ws.freeze_panes = "A4"

w2 = wb.create_sheet("2025 소득금액조정")
w2.append(["구분", "과목", "금액", "소득처분"]); [w2.append(list(a)) for a in ADJ_2025]
w2.append([]); w2.append(["※ 세무조정계산서 PDF 26쪽을 눈으로 옮김. 합계 익금 126,624,258 / 손금 15,895,450 검사함"])
for c in w2["C"]: c.number_format = "#,##0"
for col, w in zip("ABCD", (20, 30, 15, 14)): w2.column_dimensions[col].width = w

w3 = wb.create_sheet("자료 요청 목록")
w3.append(["항목", "회사에 받을 자료", "2025 때 받은 파일(인수인계 폴더)"]); w3.append(["", "", SRC25])
for r in ROWS:
    if r[5] == "자료 요청": w3.append([r[0], r[6], ""])
for col, w in zip("ABC", (18, 70, 40)): w3.column_dimensions[col].width = w
# 사업장(회사)에 보낼 간단한 요청 목록 — 회사가 읽는 말로, 금액 없이
REQ = [("자료", "2026년 12월 31일 기준 재고현황(제품·원재료·부재료)", "작년 '25년 연말 재고현황' 양식 그대로"),
       ("자료", "화재보험·자동차보험 증권(2026년 가입·갱신분)", "보험기간이 보이는 증권"),
       ("자료", "법인차량 운행기록부(2026년)", "렉서스·파나메라"),
       ("자료", "신한은행 대출현황·이자상환내역(2026년)", "은행에서 발급"),
       ("자료", "신한은행 이자소득(원천징수) 내역(2026년)", "은행에서 발급"),
       ("자료", "2026년 직원 입사·퇴사 명단(사원등록)", "고용 세액공제 계산용"),
       *([("확인", "카스인바이오 효모추출물, 동보식품 떡볶이 분말 — 제품 원료로 쓰셨나요, 그대로 파셨나요?", "")] if MAT["cnt"].get("원재료로 변경 후보") else []),
       *([("확인", "지지티에스 '판(SHEET)', 애경산업, 영림바이오텍 '퍼팩트리퀴드', 서부유통, 유진에프엔디 — 무엇을 산 것인지", "")] if MAT["cnt"].get("확인") or MAT["cnt"].get("부재료로 변경 후보") else []),
       ("확인", "201서6758 차량 — 렌트·리스 차량인지, 계약서", ""),
       ("확인", "경찰청 납부 7건 — 과태료(주정차 등)인지", ""),
       ("확인", "퇴직연금 가입 여부(DC/DB)", ""),
       ("확인", "2026년 주식(지분) 변동이 있었는지", ""),
       ("확인", "거래처 경조사비 지급 2건 — 청첩장·부고 등 증빙", "")]
w4 = wb.create_sheet("사업장 요청자료", 1)
w4.append(["(주)한미에프앤에프 2026년 법인 결산 — 요청 자료"]); w4["A1"].font = Font(bold=True, size=14)
w4.append([f"요청일 {datetime.date.today()} · 준비되는 대로 보내 주세요"])
w4.append(["번호", "구분", "요청 내용", "참고", "받음"])
for i, r in enumerate(REQ, 1): w4.append([i, *r, ""])
for c in w4[3]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
for row in w4.iter_rows(min_row=3):
    for c in row: c.border = box; c.alignment = Alignment(wrap_text=True, vertical="top")
for col, w in zip("ABCDE", (6, 8, 62, 30, 8)): w4.column_dimensions[col].width = w
assert len([r for r in ROWS if r[5] == "자료 요청"]) == 6 == sum(1 for r in REQ if r[0] == "자료")   # 자료 요청 6항목 = 요청자료 6줄
wb.save(OUT)

# 재검사: 다시 열어 줄 수·상태·금액이 넣은 값과 같은지
chk = load_workbook(OUT)["준비상황"]
got = [(chk.cell(r, 2).value, chk.cell(r, 6).value, chk.cell(r, 7).value) for r in range(4, chk.max_row + 1)]
assert got == [(r[0], r[4], r[5]) for r in ROWS], "재검사 다름"
from collections import Counter
print("[재검사] 통과", len(got), "항목", dict(Counter(g[2] for g in got)))
print("저장:", OUT)

# 회사에 보낼 파일: '사업장 요청자료' 시트만 (다른 시트는 내부 검토·금액 있음)
OUT2 = outdir.out("req", f"한미에프앤에프_사업장요청자료_{datetime.date.today():%Y%m%d}.xlsx")
rq = load_workbook(OUT)
for n in rq.sheetnames:
    if n != "사업장 요청자료": del rq[n]
rq.save(OUT2)
c2 = load_workbook(OUT2)
assert c2.sheetnames == ["사업장 요청자료"] and c2["사업장 요청자료"].max_row - 3 == len(REQ), "요청자료 파일 재검사 다름"
assert not any(isinstance(c.value, (int, float)) and c.value >= 1000 for row in c2["사업장 요청자료"].iter_rows() for c in row), "요청자료에 금액 같은 숫자"
print("[재검사] 사업장 요청자료", len(REQ), "줄 · 저장:", OUT2)
