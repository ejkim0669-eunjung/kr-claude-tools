# -*- coding: utf-8 -*-
"""엑셀만: 회사(cfg, --firm) 2026 결산 세무조정 준비상황 + 사업장 요청자료.
자료: 자료\\<상호>\\ tb_2026.json(시산표) · fa_2026.json(고정자산대장) · ledger_pl_2026.json(813·517·817·960 원장) + 설정 adj2025(2025 소득금액조정, 눈으로 옮김)
      + 이번 mat_compare 결과(cfg.last()['mat'], 있으면).
근거 쪽수 = 2026년 귀속 법인결산과 세무조정 교재의 인쇄 쪽(2026-12-24 대조). 항목 상태는 시산표에 그 계정 잔액이 있을 때만 '자료 요청/확인 필요', 없으면 '해당 없음'. 회사 고유 문구 = 설정 notes·req_hint·req_extra·extra_rows·status.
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
fa = [] if "cars" in C else cfg.load("fa_2026.json")["rows"]
cars = C["cars"] if "cars" in C else [r["nm_fixast"] for r in fa if str(r.get("cd_acctit"))[:3] == "208" and not any(k in r["nm_fixast"] for k in C.get("car_exclude", []) + ["화물", "승합", "트럭", "덤프", "지게차"])]   # 업무용승용차 규정 = 승용차만

sales = -sum(bal(c) for c in tb if "401" <= c <= "419")
ent = bal("813"); ent_lim = 36000000 + min(sales, 10_000_000_000) * 0.003 + max(sales - 10_000_000_000, 0) * 0.002
gj = [r for r in real("813") if re.search("경조|조의|부의|축의|화환", r.get("nm_remark") or "")]
gj_over = [r for r in gj if cha(r) > 200000]
FINE = re.compile("경찰청|과태료|가산세|범칙|벌금|체납")
_txt = lambda r: (r.get("nm_remark") or "") + (r.get("nm_trade") or "")
fine = [r for c in ("960", "817", "517") for r in real(c) if FINE.search(_txt(r))]
paid = [r for c in ("960", "817", "517") for r in real(c) if re.search("인정[상사]여", _txt(r)) and r not in fine]   # 인정상여 원천세 대납
ar, allow = bal("108") + bal("110") + bal("112"), -(bal("109") + bal("111") + bal("113"))   # 외상매출금·받을어음·공사미수금
INV = ("146", "150", "153", "156", "162", "168", "169")
RND = ("809", "823", "834", *[c for c in tb if c in ("804", "805") and "연구" in tb[c]["nm_acctitpr"]]); rnd = sum(bal(c) for c in RND)
inv = sum(bal(c) for c in INV)
MAT = None
if cfg.last().get("mat") and os.path.exists(cfg.last()["mat"]):
    _mc = load_workbook(cfg.last()["mat"]); _s3, _s2 = _mc["확인할 줄"], _mc["거래처 비교"]
    MAT = {"n": _s3.max_row - 1, "cnt": Counter(_s3.cell(r, 7).value for r in range(2, _s3.max_row + 1)),
           "b25": sum(1 for r in range(2, _s2.max_row + 1) if (_s2.cell(r, 3).value or 0) > 0),
           "b26": sum(1 for r in range(2, _s2.max_row + 1) if (_s2.cell(r, 5).value or 0) > 0)}
PL_DAY = datetime.date.fromtimestamp(os.path.getmtime(cfg.p("ledger_pl_2026.json")))
D = f"시산표 {datetime.date.fromtimestamp(os.path.getmtime(cfg.p('tb_2026.json')))} 조회 누계"
NOTE = C.get("notes", {})
nt = lambda k, s: s + (" " + NOTE[k] if k in NOTE else "")
NA = "해당 없음(시산표 기준)"
L25 = C.get("last25", {})   # 항목 → 2025 세무조정 칸(신고서에서 눈으로 옮김)
nm = lambda *cs: " + ".join(f"{c} {tb[c]['nm_acctitpr']}" for c in cs if bal(c))

# (항목, 근거, 2025 조정, 2026 장부 현황, 값, 상태, 할 일·필요 자료)
ROWS = [
 ("결산 감가상각", "법인세법 23조(결산조정)", adj("감가상각", "상각충당금", "국고보조금"), f"결산자료입력 {N}월까지 반영('{N}월 귀속 결산자료입력' 파일, 경비구분 = 안분 시트)", None, "준비됨",
  nt("결산 감가상각", "12월 결산 때 연 상각비로 다시 계상, 상각범위액 시부인(190쪽). 세액감면을 받으면 상각범위액까지 의무 상각 — 모자라면 신고조정 손금산입(210~212쪽). 국고보조금 자산은 일시상각충당금도 상각분만큼 양쪽 조정(353쪽).")),
 ("업무용승용차", "법인세법 27조의2", adj("승용차", "감가상각비("), f"{C.get('cars_src', '대장')} 승용차 {len(cars)}대" + (": " + ", ".join(cars) if cars else "") + " / 차량유지비(제조+공사+판관, 화물차분 포함). 감가상각비·보험료·자동차세는 따로 더할 것",
  bal("522") + bal("622") + bal("822"), "자료 요청" if cars or has("522", "622", "822") else NA,
  nt("업무용승용차", "업무전용자동차보험 증권(미가입이면 전액 부인)·운행기록부(없으면 1,500만×보유월/12까지). 관련비용 = 감가상각·보험·세금·유류·수선·통행료 합, 감가상각은 800만×보유월/12 한도(18~21·222~225쪽). 9인승 이상 승합·경차(1,000cc 이하)는 제외. 지난해 한도초과 유보·이월이 있으면 추인.")),
 ("기업업무추진비", "법인세법 25조", adj("접대비", "기업업무"), f"813 누계 / 한도(중소 3,600만 + 수입금액×0.3%, 수입금액={D})", ent,
  NA if not ent else "확인 필요" if ent > ent_lim * 0.8 or gj_over else "준비됨",
  f"한도 계산값 {round(ent_lim):,} (중소기업 가정·짐작, 276쪽)." + (f" ★한도초과 {round(ent - ent_lim):,} 손금불산입(기타사외유출) — 연말 매출이 늘면 다시 계산." if ent > ent_lim else "")
  + f" 경조사비 {len(gj)}건 중 20만원 초과 {len(gj_over)}건(증빙 없으면 그 건 전액 부인), 3만원 초과 적격증빙 없는 금액을 먼저 부인한 뒤 한도 계산. 문화비·전통시장 사용분은 추가 한도(조특법 136조)."),
 ("세금과공과·과태료", "법인세법 21조", adj("세금과공과", "가산세", "과태료", "잡손실"), f"원장 적요·거래처에 과태료·가산세 낱말 {len(fine)}건(짐작)" + (f", 인정상여 세금 대납 {len(paid)}건" if paid else ""), round(sum(cha(r) for r in fine + paid)) or None,
  "확인 필요" if fine or paid else "준비됨", nt("세금과공과·과태료", "과태료·가산세·건강보험 연체금·대신 낸 원천세면 손금불산입(303~304쪽), 산재보험 연체금은 손금. 세금과공과명세서.")),
 ("법인세등", "법인세법 21조", adj("법인세"), "998 법인세등(중간예납 등) / 136 선납세금", bal("998"), "준비됨",
  "연말 법인세 추산 계상 뒤 전액 손금불산입. 선납세금 = 중간예납 + 이자 원천징수 대조. 2026년 개시 사업연도 세율 10·20·22·25%(385쪽)"),
 ("대손충당금", "법인세법 34조", adj("대손"), f"설정대상 채권({nm('108', '110', '112') or '없음'}) {ar:,} / 1% 한도 {round(ar*0.01):,} / 금액 = 대손충당금 잔액", allow,
  NA if not ar else "확인 필요" if allow > ar * 0.01 else "준비됨", "기말 채권 잔액 확정 뒤 12/31 전표로 보충 설정(결산조정이라 전표가 없으면 손금 0), 1%와 대손실적률 중 큰 것(253~255쪽). 가지급금·부가세 환급 미수금은 빼고, 120 미수금은 성격을 보고 더함"),
 ("재고자산", "법인세법 42조", adj("재고"), "장부 잔액: " + (nm(*INV) or "없음"), inv, "자료 요청" if inv else NA,
  nt("재고자산", f"{Y} 연말 재고현황 받아 기말재고 반영.")),
 *([("원재료·부재료 구분", "법인세법 42조(재고)", "-", f"부재료 거래처 {MAT['b25']}→{MAT['b26']}곳 (_원재료_부재료_2025비교)", bal("162"),
    "확인 필요" if MAT["n"] else "준비됨",
    ("확인할 줄 " + ", ".join(f"{k} {v}줄" for k, v in MAT["cnt"].items()) + " — 회사에 품목 용도 물은 뒤 고치기") if MAT["n"] else "확인할 줄 없음")] if MAT else []),
 ("선급비용", "법인세법 40조", adj("선급"), "133 선급비용 잔액", bal("133"), "자료 요청" if has("133", "821", "521") else NA,
  nt("선급비용", "보험증권으로 미경과분 계산(307쪽).")),
 ("차입금·이자비용", "법인세법 28조", adj("이자", "차입"), (nm("260", "293", "257", "274") or "차입금 잔액 없음") + " / 금액 = 931 이자비용", bal("931"),
  "자료 요청" if has("260", "293", "257", "931") else "확인 필요" if has("274") else NA, nt("차입금·이자비용", "대출현황·이자상환내역, 12월 미지급이자(262) 기간경과분.")),
 ("가지급금 인정이자", "법인세법 52조·28조", adj("인정이자", "가지급"), "134 가지급금 잔액", bal("134"),
  "확인 필요" if has("134") else NA, "대여 내역·약정서, 날짜별 적수로 인정이자 계산(가중평균차입이자율, 차입금이 없으면 당좌대출이자율 4.6%, 308~322쪽)·지급이자 손금불산입(330쪽)" if has("134") else "대표 관련 미수금(120)·선급금(131) 성격만 한 번 더 보기"),
 ("이자수익 원천징수", "법인세법 73조", "원천납부세액명세서", "901 이자수익" + (f" / 116 미수수익 잔액 {bal('116'):,}" if has("116") else ""), -bal("901"), "자료 요청" if has("901") else NA,
  nt("이자수익 원천징수", "이자소득(원천징수) 자료. 원천징수되는 예금이자의 미수분은 익금불산입 유보(132~133쪽).")),
 ("임대료·간주임대료", "부가세법 29조", adj("임대"), "411 임대료수입 / 294 임대보증금", -bal("411"), "확인 필요" if has("411", "294") else NA,
  nt("임대료·간주임대료", "간주임대료 부가세 처리 확인.")),
 ("퇴직급여", "법인세법 33조", adj("퇴직"), (nm("806", "808", "508", "609") or "퇴직급여 비용 없음") + " / 295 퇴직급여충당부채", sum(bal(c) for c in ("806", "808", "508", "609")),
  "준비됨" if has("295") else "확인 필요" if has("806", "808", "508", "609") else NA, nt("퇴직급여", "퇴직연금(DC/DB) 가입 여부·연말 추계액(퇴직급여 추계액 명령). DC 는 납입액 손금(임원은 퇴직 때 한도), DB 는 신고조정(244~250쪽).")),
 ("통합고용세액공제", "조특법 29조의8", "2025 공제 여부(상시근로자 명세서)", f"{Y} 상시근로자 수", None, "자료 요청" if has("801", "802", "503") else NA,
  f"{Y} 사원등록(입·퇴사), 상시근로자 증감 계산(586~594쪽). 2026년 증가분은 새 방식(인원이 줄어도 추가납부 없음), 2025년까지 공제받은 분의 2·3차 공제와 추가납부는 종전 방식(2025.12.23 개정 부칙 34조)"),
 *([("연구·인력개발비 세액공제", "조특법 10조", "연구·인력개발비 명세서", nm(*RND) + " (공제 대상액이 아니라 관련 계정 합계)", rnd, "자료 요청",
    nt("연구·인력개발비 세액공제", "중소기업 25%, 최저한세 적용 안 함(658~659·679쪽). 연구소 전담요원 인건비만 — 퇴직급여·행정사무·주주임원(10% 초과 등) 제외."))] if rnd else []),
 ("세액감면·최저한세", "조특법 6조·7조·132조", "세액감면신청서·최저한세", f"매출 누계(401~419)", round(sales), "확인 필요",
  nt("세액감면·최저한세", "지난해 감면 종류·기간이 그대로인지(업종·소재지), 중소기업기준검토표. 최저한세 7%, 고용 관련 공제세액에는 농어촌특별세 20%(678~683쪽)")),
 *([("기부금", "법인세법 24조", adj("기부금"), nm("933"), bal("933"), "자료 요청", "기부금영수증·지정단체 여부, 일반기부금은 소득의 10% 한도, 기부금명세서(363~368쪽)")] if has("933") else []),
 *([("수입배당금 익금불산입", "법인세법 18조의2", adj("배당"), nm("903"), -bal("903"), "확인 필요", "출자비율 50% 이상 100%·20~50% 80%·20% 미만 30% 익금불산입, 지급이자 차감, 배당기준일 전 3개월 안에 취득한 주식 제외(157~158쪽)")] if has("903") else []),
 *([("출자금·매도가능증권 평가", "법인세법 42조", adj("출자금", "매도가능증권"), nm("178", "183", "196", "981", "982"), bal("178") + bal("183") + bal("196"), "확인 필요", "평가손익은 유보와 기타로 양쪽 조정(286쪽). 연말 출자확인서로 평가 뒤 지난해 유보에 이어 적기")] if has("178", "183", "196", "981", "982") else []),
 *([("투자자산처분이익", "법인세법 42조", "-", nm("915"), -bal("915"), "자료 요청", "무엇을 처분했는지, 세무상 취득가액·남은 유보가 있으면 같이 정리")] if has("915") else []),
 *([("공사수입 귀속(진행률)", "법인세법 40조·영 69조", "-", nm("407"), -bal("407"), "확인 필요", "연말에 걸친 현장의 계약기간·진행률. 장기공사는 진행률, 중소기업의 1년 미만 단기공사는 완성 기준 신고조정 가능(142~145쪽)")] if has("407") else []),
 ("주식등변동상황명세서", "법인세법 119조", "지난해 제출", "-", None, "확인 필요", f"{Y} 주식 변동 있는지 회사에 묻기"),
 *[tuple(x) for x in C.get("extra_rows", [])],
]
ST = C.get("status", {})
assert not (set(ST) | set(NOTE) | set(L25)) - {r[0] for r in ROWS}, "설정에 없는 항목 이름"
ROWS = [r[:2] + (L25.get(r[0], r[2]),) + r[3:5] + (ST.get(r[0], r[5]), nt(r[0], r[6]) if NOTE.get(r[0], "") not in r[6] else r[6]) for r in ROWS]   # nt 를 안 쓰는 줄에도 notes 붙임
assert all(r[5] for r in ROWS) and len({r[0] for r in ROWS}) == len(ROWS)

# 사업장(회사)에 보낼 요청 — 회사가 읽는 말, 금액 없이. 자료 = '자료 요청' 항목마다 한 줄
HINT = C.get("req_hint", {})
REQTXT = {"재고자산": f"{Y}년 12월 31일 기준 재고현황(품목·수량·단가)", "선급비용": f"보험증권(화재·자동차 등, {Y}년 가입·갱신분)",
          "업무용승용차": f"법인차량 운행기록부({Y}년)·업무전용자동차보험 증권", "차입금·이자비용": f"대출현황·이자상환내역({Y}년)",
          "이자수익 원천징수": f"이자소득(원천징수) 내역({Y}년)", "통합고용세액공제": f"{Y}년 직원 입사·퇴사 명단(사원등록)",
          "퇴직급여": f"{Y}년 퇴직연금 자료", "연구·인력개발비 세액공제": "연구소(전담부서) 인정서·연구원 명단·연구노트",
          "기부금": f"기부금영수증({Y}년)", "투자자산처분이익": f"{Y}년에 처분·해지한 투자상품(예금·보험·증권) 내역서"}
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
