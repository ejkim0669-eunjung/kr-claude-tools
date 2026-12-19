# -*- coding: utf-8 -*-
"""엑셀만: 회사(cfg, --firm) 2026 결산 세무조정 준비상황 + 사업장 요청자료.
자료: 자료\\<상호>\\ tb_2026.json(시산표) · fa_2026.json(고정자산대장) · ledger_pl_2026.json(813·517·817·960 원장) + 설정 adj2025(2025 소득금액조정, 눈으로 옮김)
      + 이번 mat_compare 결과(cfg.last()['mat'], 있으면).
항목 상태는 시산표에 그 계정 잔액이 있을 때만 '자료 요청/확인 필요', 없으면 '해당 없음'. 회사 고유 문구 = 설정 notes·req_hint·req_extra·extra_rows·status.
인자: 끝달"""
import sys, os, json, re, datetime
from collections import Counter
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, HERE); import cfg
C = cfg.CONF; N = int(sys.argv[1]); Y = 2026
OUT = cfg.out("adj", f"{cfg.NAME}_세무조정_준비상황_{cfg.TODAY}.xlsx")

ADJ = [tuple(a) for a in C.get("adj2025", [])]
if C.get("adj2025_sum"):
    assert [sum(a[2] for a in ADJ if a[0].startswith(k)) for k in ("익금", "손금")] == C["adj2025_sum"], "2025 소득금액조정 합계 ≠ 설정 합계"
def adj(*words):   # 2025 조정 중 낱말 든 것
    hit = [f"{a[1]} {a[2]:,} {a[3]}" for a in ADJ if any(w in a[1] for w in words)]
    return "; ".join(hit) if hit else ("조정 없음" if ADJ else "2025 세무조정계산서 미입력")

tb = {r["cd_acctit"][:3]: r for r in cfg.load("tb_2026.json")["main_rows"] if r.get("cd_acctit")}
def bal(c):   # 차변잔액 − 대변잔액 (없는 계정 0)
    r = tb.get(c); return 0 if not r else round(float(r.get("llp") or 0) - float(r.get("rrp") or 0))
has = lambda *cs: any(bal(c) for c in cs)
L = cfg.load("ledger_pl_2026.json")
real = lambda c: [r for r in L.get(c + "00", {}).get("rows", []) if r.get("da_date") and "계 ]" not in (r.get("nm_remark") or "")]
cha = lambda r: float(r.get("mn_bungae_cha") or 0)
fa = cfg.load("fa_2026.json")["rows"]
cars = [r["nm_fixast"] for r in fa if str(r.get("cd_acctit"))[:3] == "208" and not any(k in r["nm_fixast"] for k in C.get("car_exclude", []) + ["화물", "승합", "트럭", "덤프", "지게차"])]   # 업무용승용차 규정 = 승용차만

sales = -sum(bal(c) for c in tb if "401" <= c <= "419")
ent = bal("813"); ent_lim = 36000000 + min(sales, 10_000_000_000) * 0.003 + max(sales - 10_000_000_000, 0) * 0.002
gj = [r for r in real("813") if re.search("경조|조의|부의|축의|화환", r.get("nm_remark") or "")]
gj_over = [r for r in gj if cha(r) > 200000]
FINE = re.compile("경찰청|과태료|가산세|범칙|벌금|체납")
fine = [r for c in ("960", "817", "517") for r in real(c) if FINE.search((r.get("nm_remark") or "") + (r.get("nm_trade") or ""))]
ar, allow = bal("108"), -bal("109")
INV = ("146", "150", "153", "162", "168", "169")
inv = sum(bal(c) for c in INV)
MAT = None
if cfg.last().get("mat") and os.path.exists(cfg.last()["mat"]):
    _mc = load_workbook(cfg.last()["mat"]); _s3, _s2 = _mc["확인할 줄"], _mc["거래처 비교"]
    MAT = {"n": _s3.max_row - 1, "cnt": Counter(_s3.cell(r, 7).value for r in range(2, _s3.max_row + 1)),
           "b25": sum(1 for r in range(2, _s2.max_row + 1) if (_s2.cell(r, 3).value or 0) > 0),
           "b26": sum(1 for r in range(2, _s2.max_row + 1) if (_s2.cell(r, 5).value or 0) > 0)}
PL_DAY = datetime.date.fromtimestamp(os.path.getmtime(cfg.p("ledger_pl_2026.json")))
D = f"시산표 {datetime.date.today()} 조회 누계"
NOTE = C.get("notes", {})
nt = lambda k, s: s + (" " + NOTE[k] if k in NOTE else "")
NA = "해당 없음(시산표 기준)"

# (항목, 근거, 2025 조정, 2026 장부 현황, 값, 상태, 할 일·필요 자료)
ROWS = [
 ("결산 감가상각", "법인세법 23조(결산조정)", adj("감가상각"), f"결산자료입력 {N}월까지 반영('{N}월 귀속 결산자료입력' 파일, 경비구분 = 안분 시트)", None, "준비됨",
  nt("결산 감가상각", "12월 결산 때 연 상각비로 다시 계상, 상각범위액 시부인.")),
 ("업무용승용차", "법인세법 27조의2", adj("승용차", "감가상각비("), f"대장 승용차 {len(cars)}대" + (": " + ", ".join(cars) if cars else "") + " / 차량유지비(제조+판관)",
  bal("522") + bal("822"), "자료 요청" if cars or has("522", "822") else NA,
  nt("업무용승용차", "업무전용자동차보험 증권·운행기록부, 감가상각 연 800만 한도, 지난해 유보 추인.")),
 ("기업업무추진비", "법인세법 25조", adj("접대비", "기업업무"), f"813 누계 / 한도(중소 3,600만 + 수입금액×0.3%, 수입금액={D})", ent,
  NA if not ent else "확인 필요" if ent > ent_lim * 0.8 or gj_over else "준비됨",
  f"한도 계산값 {round(ent_lim):,} (중소기업 가정·짐작). 경조사비 {len(gj)}건 중 20만원 초과 {len(gj_over)}건(초과분 손금불산입), 3만원 초과 적격증빙 확인"),
 ("세금과공과·과태료", "법인세법 21조", adj("세금과공과", "가산세", "과태료"), f"원장 적요·거래처에 과태료·가산세 낱말 {len(fine)}건(짐작)", round(sum(cha(r) for r in fine)) or None,
  "확인 필요" if fine else "준비됨", nt("세금과공과·과태료", "과태료·가산세면 손금불산입, 세금과공과명세서.")),
 ("법인세등", "법인세법 21조", adj("법인세"), "998 법인세등(중간예납 등) / 136 선납세금", bal("998"), "준비됨",
  "연말 법인세 추산 계상 뒤 전액 손금불산입. 선납세금 = 중간예납 + 이자 원천징수 대조"),
 ("대손충당금", "법인세법 34조", adj("대손"), f"108 외상매출금 대비 109 대손충당금 잔액 / 1% 한도 {round(ar*0.01):,}", allow,
  NA if not ar else "확인 필요" if allow > ar * 0.01 else "준비됨", "기말 채권 잔액 확정 뒤 보충 설정(결산조정), 대손실적률 계산"),
 ("재고자산", "법인세법 42조", adj("재고"), "상품·제품·원재료·부재료·미착품·재공품 장부 잔액", inv, "자료 요청" if inv else NA,
  nt("재고자산", f"{Y} 연말 재고현황 받아 기말재고 반영.")),
 *([("원재료·부재료 구분", "법인세법 42조(재고)", "-", f"부재료 거래처 {MAT['b25']}→{MAT['b26']}곳 (_원재료_부재료_2025비교)", bal("162"),
    "확인 필요" if MAT["n"] else "준비됨",
    ("확인할 줄 " + ", ".join(f"{k} {v}줄" for k, v in MAT["cnt"].items()) + " — 회사에 품목 용도 물은 뒤 고치기") if MAT["n"] else "확인할 줄 없음")] if MAT else []),
 ("선급비용", "법인세법 40조", adj("선급"), "133 선급비용 잔액", bal("133"), "자료 요청" if has("133", "821", "521") else NA,
  nt("선급비용", "보험증권으로 미경과분 계산.")),
 ("차입금·이자비용", "법인세법 28조", adj("이자", "차입"), "260 단기차입금 + 293 장기차입금 + 257 주임종단기차입금 / 931 이자비용", bal("931"),
  "자료 요청" if has("260", "293", "257", "931") else NA, nt("차입금·이자비용", "대출현황·이자상환내역, 12월 미지급이자(262) 기간경과분.")),
 ("가지급금 인정이자", "법인세법 52조·28조", adj("인정이자", "가지급"), "134 가지급금 잔액", bal("134"),
  "확인 필요" if has("134") else NA, "대여 내역·약정서, 인정이자·지급이자 손금불산입 계산" if has("134") else "대표 관련 미수금(120)·선급금(131) 성격만 한 번 더 보기"),
 ("이자수익 원천징수", "법인세법 73조", "원천납부세액명세서", "901 이자수익", -bal("901"), "자료 요청" if has("901") else NA,
  nt("이자수익 원천징수", "이자소득(원천징수) 자료.")),
 ("임대료·간주임대료", "부가세법 29조", adj("임대"), "411 임대료수입 / 294 임대보증금", -bal("411"), "확인 필요" if has("411", "294") else NA,
  nt("임대료·간주임대료", "간주임대료 부가세 처리 확인.")),
 ("퇴직급여", "법인세법 33조", adj("퇴직"), "806·508 퇴직급여 비용 / 295 퇴직급여충당부채", bal("806") + bal("508"),
  "준비됨" if has("295") else "확인 필요" if has("806", "508") else NA, "퇴직연금(DC/DB) 가입 여부·연말 추계액(퇴직급여 추계액 명령)"),
 ("통합고용세액공제", "조특법 29조의8", "2025 공제 여부(상시근로자 명세서)", f"{Y} 상시근로자 수", None, "자료 요청" if has("801", "802", "503") else NA,
  f"{Y} 사원등록(입·퇴사), 지난해 대비 인원 증감 → 공제·사후관리 추가납부"),
 ("세액감면·최저한세", "조특법 7조 등", "세액감면신청서·최저한세", "-", None, "확인 필요", "지난해 감면 종류 그대로인지(업종·소재지), 중소기업기준검토표"),
 ("주식등변동상황명세서", "법인세법 119조", "지난해 제출", "-", None, "확인 필요", f"{Y} 주식 변동 있는지 회사에 묻기"),
 *[tuple(x) for x in C.get("extra_rows", [])],
]
ST = C.get("status", {})
ROWS = [r[:5] + (ST.get(r[0], r[5]),) + r[6:] for r in ROWS]
assert all(r[5] for r in ROWS) and len({r[0] for r in ROWS}) == len(ROWS)

# 사업장(회사)에 보낼 요청 — 회사가 읽는 말, 금액 없이. 자료 = '자료 요청' 항목마다 한 줄
HINT = C.get("req_hint", {})
REQTXT = {"재고자산": f"{Y}년 12월 31일 기준 재고현황(품목·수량·단가)", "선급비용": f"보험증권(화재·자동차 등, {Y}년 가입·갱신분)",
          "업무용승용차": f"법인차량 운행기록부({Y}년)·업무전용자동차보험 증권", "차입금·이자비용": f"대출현황·이자상환내역({Y}년)",
          "이자수익 원천징수": f"이자소득(원천징수) 내역({Y}년)", "통합고용세액공제": f"{Y}년 직원 입사·퇴사 명단(사원등록)"}
DEFHINT = {"재고자산": "", "선급비용": "보험기간이 보이는 증권", "업무용승용차": "", "차입금·이자비용": "은행에서 발급",
           "이자수익 원천징수": "은행에서 발급", "통합고용세액공제": "고용 세액공제 계산용"}
need = [r[0] for r in ROWS if r[5] == "자료 요청"]
REQ = [("자료", REQTXT.get(k, k), HINT.get(k, DEFHINT.get(k, ""))) for k in need]
if fine: REQ.append(("확인", f"과태료·가산세로 보이는 납부 {len(fine)}건 — 무엇인지(주정차 등)", ""))
if any(r[0] == "가지급금 인정이자" and r[5] == "확인 필요" for r in ROWS): REQ.append(("확인", "대표·임직원 대여금(가지급금) 내역과 약정서", ""))
if any(r[0] == "퇴직급여" and r[5] == "확인 필요" for r in ROWS): REQ.append(("확인", "퇴직연금 가입 여부(DC/DB)", ""))
REQ.append(("확인", f"{Y}년 주식(지분) 변동이 있었는지", ""))
if gj_over: REQ.append(("확인", f"거래처 경조사비 지급 {len(gj_over)}건 — 청첩장·부고 등 증빙", ""))
assert sum(1 for r in REQ if r[0] == "자료") == len(need)   # 자료 요청 항목 = 요청 줄
for kind, text, hint, cond in C.get("req_extra", []):
    if not cond or (cond.startswith("mat:") and MAT and any(MAT["cnt"].get(k) for k in cond[4:].split("|"))):
        REQ.append((kind, text, hint))

wb = Workbook(); ws = wb.active; ws.title = "준비상황"
thin = Side(style="thin", color="999999"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
COLOR = {"준비됨": "E2EFDA", "자료 요청": "FCE4D6", "확인 필요": "FFF2CC"}
ws.append([f"{cfg.FULL} {Y} 결산 세무조정 준비상황"])
ws.append([f"작성 {datetime.date.today()} · 장부 = {D} · 2025 조정 = {C.get('adj2025_note', '설정 adj2025 없음')} · '짐작' 표시는 확인 전 · 손익 원장(과태료·경조사비) = {PL_DAY} 읽음"])
ws.append(["번호", "항목", "근거", "2025 세무조정", f"{Y} 장부 현황", "금액", "준비상황", "할 일·필요 자료"])
for i, r in enumerate(ROWS, 1):
    ws.append([i, *r])
    if r[5] in COLOR: ws.cell(ws.max_row, 7).fill = PatternFill("solid", fgColor=COLOR[r[5]])
ws["A1"].font = Font(bold=True, size=14)
for c in ws[3]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
for row in ws.iter_rows(min_row=3):
    for c in row: c.border = box; c.alignment = Alignment(wrap_text=True, vertical="top")
for col, w in zip("ABCDEFGH", (5, 16, 16, 28, 40, 15, 12, 55)): ws.column_dimensions[col].width = w
for row in ws.iter_rows(min_row=4, min_col=6, max_col=6): row[0].number_format = "#,##0"
ws.freeze_panes = "A4"

w4 = wb.create_sheet("사업장 요청자료")
w4.append([f"{cfg.FULL} {Y}년 법인 결산 — 요청 자료"]); w4["A1"].font = Font(bold=True, size=14)
w4.append([f"요청일 {datetime.date.today()} · 준비되는 대로 보내 주세요"])
w4.append(["번호", "구분", "요청 내용", "참고", "받음"])
for i, r in enumerate(REQ, 1): w4.append([i, *r, ""])
for c in w4[3]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9E1F2")
for row in w4.iter_rows(min_row=3):
    for c in row: c.border = box; c.alignment = Alignment(wrap_text=True, vertical="top")
for col, w in zip("ABCDE", (6, 8, 62, 30, 8)): w4.column_dimensions[col].width = w

w2 = wb.create_sheet("2025 소득금액조정")
w2.append(["구분", "과목", "금액", "소득처분"]); [w2.append(list(a)) for a in ADJ]
w2.append([]); w2.append([f"※ {C.get('adj2025_note', '2025 세무조정계산서 소득금액조정합계표를 설정 adj2025 에 넣으면 나옴')}"])
for c in w2["C"]: c.number_format = "#,##0"
for col, w in zip("ABCD", (20, 30, 15, 14)): w2.column_dimensions[col].width = w

w3 = wb.create_sheet("자료 요청 목록")
w3.append(["항목", "회사에 받을 자료(내부 메모)", "지난해 받은 파일"]); w3.append(["", "", C.get("src25", "")])
for r in ROWS:
    if r[5] == "자료 요청": w3.append([r[0], r[6], ""])
for col, w in zip("ABC", (18, 70, 40)): w3.column_dimensions[col].width = w
wb.save(OUT)

# 재검사: 다시 열어 줄 수·상태·금액
chk = load_workbook(OUT)["준비상황"]
got = [(chk.cell(r, 2).value, chk.cell(r, 6).value, chk.cell(r, 7).value) for r in range(4, chk.max_row + 1)]
assert got == [(r[0], r[4], r[5]) for r in ROWS], "재검사 다름"
print("[재검사] 통과", len(got), "항목", dict(Counter(g[2] for g in got)))
print("저장:", OUT)

# 회사에 보낼 파일: '사업장 요청자료' 시트만
OUT2 = cfg.out("req", f"{cfg.NAME}_사업장요청자료_{cfg.TODAY}.xlsx")
rq = load_workbook(OUT)
for n in rq.sheetnames:
    if n != "사업장 요청자료": del rq[n]
rq.save(OUT2)
c2 = load_workbook(OUT2)
assert c2.sheetnames == ["사업장 요청자료"] and c2["사업장 요청자료"].max_row - 3 == len(REQ), "요청자료 파일 재검사 다름"
assert not any(isinstance(c.value, (int, float)) and c.value >= 1000 for row in c2["사업장 요청자료"].iter_rows() for c in row), "요청자료에 금액 같은 숫자"
print("[재검사] 사업장 요청자료", len(REQ), "줄 (자료", sum(1 for r in REQ if r[0] == "자료"), "· 확인", sum(1 for r in REQ if r[0] == "확인"), ") · 저장:", OUT2)
