# -*- coding: utf-8 -*-
"""엑셀만: 결산 확인 엑셀(이익율 2025 비교·확인할 것·계정 후보·매입 검토·감가상각·같은 금액 겹침). 사용: python -I build.py   (먼저 도화기술_결산대조·피티솔루션_결산 자료가 있어야 함)"""
import sys, os, re, shutil, tempfile, datetime, collections
sys.path[:0] = [os.path.dirname(os.path.abspath(__file__)), r"C:\hometax-axtax"]
import core as C
from axtax_common import excel_batch
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
B = os.path.join(os.path.expanduser("~"), "Desktop", "2026년 귀속 결산", "피티,도화구조,도화기술"); DAY = f"{datetime.date.today():%Y%m%d}"
YEL, GRY = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="D9E1F2")
# 결제대행사 이름은 무엇을 샀는지 알려 주지 않아 계정 비교에서 뺌
VAN = re.compile(r"정보통신|토스페이먼츠|사이버결제|이니시스|네이버파이낸셜|헥토파이낸셜|카카오페이|나이스페이|스마트로")
SITE = {"외주공사비", "설계용역비", "외주용역비"}      # 공사·설계 외주는 본업 원가
def skip(x):
    w = x["why"]
    if "③" in w: return False
    if VAN.search(x["rem"] + x["tr"]): return True
    if x["nm"] in SITE or x["nm"] in ("감가상각비",): return True
    if re.search(r"연금|건강|고용|산재|보험", x["rem"] + x["tr"]) and x["nm"] in ("경상연구개발비", "보험료", "세금과공과금", "잡이익"): return True   # 연구원 몫 나눔·고용지원금
    return bool(re.search(r"KTX", x["rem"]) and x["nm"] == "여비교통비")
def buyskip(l, kind, memo):
    a = C.s(l["nm_acctit"])
    return (a in SITE or l["ty_mth2"] == 53 and kind == "불공?" and ("접대비" in a or not re.search("세트|선물", C.s(l["nm_good"])))
            or "인테리어" in memo and not re.search("설비공사|인테리어", C.s(l["nm_good"])) or "처분" in memo and "보고서" in C.s(l["nm_good"]))
CHK = {
 "도화기술": [
  ("계정", "한국철도공사(KTX) 줄이 여비교통비와 차량유지비로 나뉘어 있음", "승차권이면 여비교통비로 모으는 것이 맞음 — '계정 후보' 시트"),
  ("부가세", "4월 셀토스 구입은 불공으로 되어 있음", "업무용승용차 — 전용보험 가입·운행기록부 확인, 상각비 한도(연 800만원) 계산 대상"),
  ("감가상각", "자산별 상각비 다시 계산 = 고정자산대장 = 장부", "소프트웨어 국고보조금 상계분까지 맞음"),
  ("일반전표", "차변·대변이 안 맞는 전표 없음", "거래처 빈 줄: 외상매출금 2줄, 미지급금 1줄"),
  ("겹침", "1월 5일 경산건업(주) 같은 금액 입금 2줄", "통장에 실제 2번 들어왔는지 확인"),
  ("세금 납부", "국세 13건은 장부와 모두 같음. 지방세(강남구)는 10건 중 8건 같음, 2건은 장부에 없음 ('국세납부_장부대조' 엑셀)", "12월 2일 등록면허세(법무사 대납)와 12월 자동차세를 장부에 넣을지 결정"),
 ],
 "피티솔루션": [
  ("매입", "7월 23일 효성전기 유압펌프 — 기계장치로 바뀌었고 고정자산대장에도 등록됨", "3분기 신고 때 고정자산매입 구분에 넣었는지만 확인"),
  ("매입", "ADAPT 구독(Subscription) 4건이 비품으로 자산 처리되어 상각 중", "기간이 정해진 구독이면 선급비용·지급수수료로 기간 안분하는 것이 맞는지 확인. 2025-10월분은 5개월짜리"),
  ("매입", "11월 19일 이룸농장 계산서는 품명의 수량×단가와 공급가액이 맞지 않음", "품명에 첫 줄만 적혔을 수 있음(짐작) — 계산서 원본 확인. 접대비 한도에도 영향"),
  ("계정", "강선 절단기 수리가 9월은 수선비, 10월은 원재료", "같은 일이면 수선비로 통일"),
  ("계정", "9월 드릴 수리·냉난방기 이전설치가 소모품비 (10월 드릴 수리는 수선비로 고쳐짐)", "수선비 검토"),
  ("계정", "12월 19일 이자비용 대변에 소액 4줄, 적요·거래처 없음", "예금 이자 입금이면(짐작) 이자수익으로 — 금액은 아주 작음"),
  ("계정", "명절 선물세트(굴비·갈비 등)가 복리후생비", "직원용이면 그대로, 거래처에 준 것이면 접대비"),
  ("계정", "나이스정보통신 소액 카드 줄이 차량유지비(원가·판관)와 지급수수료로 나뉨", "결제대행사 이름이라 내용은 알 수 없음 — 금액이 작아 후보에서 뺌"),
  ("세무조정", "잡손실에 주차위반 과태료·대표자 인정상여 소득세 대납이 있음", "손금불산입 대상"),
  ("세무조정", "기부금: 수녀회 매달, 대학교 2번", "기부금영수증 받아 일반기부금·특례기부금 구분"),
  ("겹침", "2월 25일 박광옥 선급금 같은 금액 3줄 (3월 19일 도화구조 배당금 선급금 2줄은 23일에 모두 정리됨, 1월 30일 산업704는 자기 통장끼리 옮긴 것)", "나눠 보낸 것인지 통장과 확인"),
  ("감가상각", "고정자산대장(12월까지) = 12월 31일 상각 전표", "기계장치(유압펌프)는 공사원가로 두기로 확정(2026-12-24). 대장 경비구분은 판관비로 남아 있음"),
  ("일반전표", "차변·대변이 안 맞는 전표 없음", "거래처 빈 줄: 미지급금 6줄, 선급금 1줄"),
  ("세금 납부", "국세 13건, 지방세(강남구) 17건이 장부와 모두 같음 ('국세납부_장부대조' 엑셀)", "종합부동산세가 어느 부동산분인지(제주 집으로 짐작), 1월 원천세 잡이익 차이 확인. 이천시·성남시·제주 지방세는 증명서가 없어 대조 안 함"),
  ("홈택스", "세금계산서·계산서는 12월 23~24일 발행 6건과 3월 부흥운송설비 2건(종이로 보임)만 위하고에 더 있음. 8월 매출은 홈택스가 2매 많고 금액은 같음", "'피티솔루션_홈택스_위하고_비교' 엑셀. 12월분은 며칠 뒤 다시 조회"),
  ("부가세", "11월 17일 삼성화재 보험료 2건 — 카드 공제에서 빼고 일반전표로 옮김", "보험 기간이 2027년까지면 내년분은 선급비용"),
  ("부가세", "카드 공제로 넣은 줄 가운데 1,961건이 국세청 분류로는 불공제", "식대·주유·편의점·결제대행이 대부분 — 공제 근거 확인. 1~9월은 이미 신고한 기간"),
 ]}

def table(wb, title, head, rows, widths, money=()):
    w = wb.create_sheet(title); w.append(head)
    for c in w[1]: c.font = Font(bold=True); c.fill = GRY
    for r in rows: w.append(r)
    for i, x in enumerate(widths): w.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = x
    for row in w.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if c.column in money: c.number_format = "#,##0"
    w.freeze_panes = "A2"; w.auto_filter.ref = w.dimensions; return w

def recalc(p):   # 수식 값까지 저장(엑셀 아닌 미리보기에서도 보이게). 같은 폴더가 아닌 임시본으로 바꿔치기
    t = os.path.join(tempfile.mkdtemp(), "x.xlsx"); before = [[c.value for c in r] for s in openpyxl.load_workbook(p) for r in s.iter_rows()]
    excel_batch([(p, t, 51)]); after = [[c.value for c in r] for s in openpyxl.load_workbook(t) for r in s.iter_rows()]
    strip = lambda t: [[v for v in r if v is not None] for r in t if any(v is not None for v in r)]
    assert strip(before) == strip(after), "다시 저장하며 내용이 달라짐"
    shutil.copyfile(t, p)

for f in ("도화기술", "피티솔루션"):
    form = os.path.join(B, f"{f} 12월 귀속 결산자료입력_20261224.xlsx")
    if f == "피티솔루션":   # 홈택스 대조 끝난 뒤 문구 갱신
        w = openpyxl.load_workbook(form); hit = 0
        for r in w["확인할 것"].iter_rows(max_col=2):
            if r[0].value == "홈택스 대조": r[1].value = "세금계산서·계산서 대조 끝 — 12월 23~24일 발행 6건과 3월 종이계산서로 보이는 2건만 위하고에 더 있음. 카드 공제 구분은 '피티솔루션_홈택스_위하고_비교' 엑셀 참고"; hit += 1
            if r[0].value == "같은 매출 두 장": r[1].value = "4월 17일 (주)까뮤이앤씨 — 금액·품목이 같은 매출 계산서 2장. 1~6월 홈택스 매수·금액이 장부와 같아 장부 중복은 아님, 발행이 맞는지만 확인"; hit += 1
        assert hit == 2; w.save(form)
    recalc(form)
    s = openpyxl.load_workbook(form, data_only=True)["Sheet1"]
    now = {C.s(r[0].value)[:2]: r[3].value for r in s.iter_rows() if re.match(r"[13458]\. (매출|판매|영업이익|법인세차감)", C.s(r[0].value))}
    y25 = {}
    for q in C.J(C.D + rf"결산준비\자료\{f}\pl_2025.json"):
        for x in q["body"] if isinstance(q["body"], list) else []:
            if C.s(x["nm_acctit"])[:1] in "ⅠⅢⅣⅤⅧ": y25[C.s(x["nm_acctit"])[:1]] = (x["mn_btotal2"], float(x["percent2"]))
    wb = openpyxl.Workbook(); w = wb.active; w.title = "이익율 비교"
    w.append([f"{f} 이익율 비교 — 2026년은 {DAY[:4]}-{DAY[4:6]}-{DAY[6:]} 위하고 결산자료입력, 2025년은 손익계산서 전기 칸"]); w["A1"].font = Font(bold=True, size=12)
    w.append([]); w.append(["구분", "2026년 금액", "2026년 이익율", "2025년 금액", "2025년 이익율", "차이(%p)"])
    for c in w[3]: c.font = Font(bold=True); c.fill = GRY
    LINES = [("매출액", "1.", "Ⅰ"), ("매출총이익", "3.", "Ⅲ"), ("영업이익", "5.", "Ⅴ"), ("법인세차감전이익", "8.", "Ⅷ")]
    for i, (nm, a, b) in enumerate(LINES, 4):
        w.append([nm, now[a], f"=B{i}/B$4", y25[b][0], f"=D{i}/D$4", f"=(C{i}-E{i})*100"])
        for col, nf in zip("BCDEF", ("#,##0", "0.00%", "#,##0", "0.00%", "0.00")): w[f"{col}{i}"].number_format = nf
        w[f"E{i}"].fill = YEL; assert abs(y25[b][0] / y25["Ⅰ"][0] * 100 - y25[b][1]) < 0.006, nm
    w.append([]); w.append(["2026년은 12월 매출·비용이 다 들어오기 전이라 확정 이익율이 아님" + (". 세전이익에는 6월 펀드 해지 이익이 들어 있음" if f == "피티솔루션" else "")])
    for col, x in zip("ABCDEF", (20, 18, 14, 18, 14, 12)): w.column_dimensions[col].width = x
    grid, inv, L = C.load(f); P, m = C.acct_marks(L); keep = [x for x in m if not skip(x)]
    tax, bm = C.buy_marks(inv); bk = [(i, k, memo) for i, (k, memo) in bm.items() if not buyskip(inv[i], k, memo)]
    table(wb, "확인할 것", ["구분", "본 것", "할 일·판단"], CHK[f], (12, 60, 70))
    d8 = lambda v: f"{str(v)[:4]}-{str(v)[4:6]}-{str(v)[6:8]}"
    table(wb, "계정 후보", ["일자", "번호", "출처", "코드", "계정", "적요", "거래처", "차변", "대변", "이유(짐작)", "많이 쓰인 계정"],
          [[d8(x["date"]), x["no"], x["src"], x["code"], x["nm"], x["rem"], x["tr"], x["cha"] or None, x["dae"] or None, x["why"], x["sug"]] for x in sorted(keep, key=lambda x: (x["why"][:1], x["code"], str(x["date"])))],
          (11, 8, 10, 8, 20, 32, 26, 14, 14, 60, 22), (8, 9))
    table(wb, "매입 검토", ["구분", "일자", "번호", "거래처", "품명", "유형", "계정", "공급가액", "부가세", "검토 내용(짐작)"],
          [[k, d8(inv[i]["da_date"]), C.s(inv[i]["no_acct"]), inv[i]["nm_trade"], inv[i]["nm_good"], inv[i]["nm_mth2"], inv[i]["nm_acctit"], C.n(inv[i]["mn_mnam"]), C.n(inv[i]["mn_vat"]), re.sub(r", [\d·…]+행과 같은 거래처면 합산|, 다른 줄: .*", "", memo)] for i, k, memo in sorted(bk, key=lambda z: (C.PR.ORDER[z[1]], inv[z[0]]["da_date"]))],
          (9, 11, 8, 26, 42, 10, 20, 14, 12, 70), (8, 9))
    dep = []
    for r in C.dep_rows(f):
        intan = r["k"] in ("특허권", "소프트웨어") and r["nm"][:3] != "바우처"   # 바우처만 대장 기초가액이 취득가 그대로
        net = r["base"] if intan else r["base"] - r["acc"]; b0 = (r["base"] + r["acc"] if intan else r["base"]) if str(r["meth"]) == "1" else net
        m12 = 12 if r["d"][:4] < "2026" else 13 - int(r["d"][4:6]); cap = net if r["k"] in ("특허권", "소프트웨어") else net - 1000
        calc = lambda mm: max(0, min(int(b0 * r["rate"] * mm / 12 + 1e-6), cap))
        dep.append([r["k"], r["nm"], d8(r["d"]), r["yrs"], r["rate"], r["m"], r["dep"], calc(r["m"]), calc(m12), "" if abs(calc(r["m"]) - r["dep"]) <= 1 else "다시 계산과 다름"])
    bad = [x for x in dep if x[9]]
    book = sum(x["cha"] - x["dae"] for x in L if x["nm"] in ("감가상각비", "무형고정자산상각")); tot = sum(x[8] for x in dep)
    dep.append(["합계", None, None, None, None, None, sum(x[6] for x in dep), sum(x[7] for x in dep), tot, f"장부 상각비 합 {book:,} / 차이 {tot - book:,}" + (" (소프트웨어 국고보조금 상계)" if f == "도화기술" else " (원 미만 버림)")])
    table(wb, "감가상각 검토", ["종류", "자산", "취득일", "년수", "상각률", "대장 월수", "대장 상각비", "다시 계산(대장 월수)", "다시 계산(12월까지)", "검토"], dep, (12, 44, 12, 7, 8, 9, 15, 18, 18, 50), (7, 8, 9))
    c = collections.Counter((x["da_date"], C.s(x["nm_acctit"]), C.s(x["nm_trade"]), C.s(x["nm_remark"]), C.n(x["mn_bungae1"]) or None, C.n(x["mn_bungae2"]) or None) for x in C.J(C.GL[f]) if max(C.n(x["mn_bungae1"]), C.n(x["mn_bungae2"])) >= 100000)
    dup = [[d8(k[0]), *k[1:], v] for k, v in sorted(c.items(), key=lambda z: C.s(z[0][0])) if v > 1]
    table(wb, "같은 날 같은 금액", ["일자", "계정", "거래처", "적요", "차변", "대변", "줄 수"], dup, (12, 18, 30, 34, 15, 15, 8), (5, 6))
    out = os.path.join(B, f"{f}_결산확인_{DAY}.xlsx"); 
    try: open(out, "ab").close()
    except PermissionError: out = out.replace(".xlsx", "_홈택스반영.xlsx")   # 사람이 열어 둔 파일은 건드리지 않음
    wb.save(out); recalc(out)
    v = openpyxl.load_workbook(out, data_only=True); err = [c.coordinate for s in v for r in s.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("#")]
    assert not err and v["계정 후보"].max_row - 1 == len(keep) and v["매입 검토"].max_row - 1 == len(bk), err
    print(f, "이익율", [(r[0], round(r[2] * 100, 2), round(r[4] * 100, 2)) for r in v["이익율 비교"].iter_rows(min_row=4, max_row=7, values_only=True)])
    fv = openpyxl.load_workbook(form, data_only=True)["Sheet1"]; print("  결산자료 파일", [(r[5].value, round(r[6].value * 100, 2)) for r in fv.iter_rows() if isinstance(r[6].value, float)])
    print("  계정 후보", len(m), "→", len(keep), "/ 매입", len(bm), "→", len(bk), "/ 상각 다름", bad, "합 차이", tot - book, "/ 겹침", len(dup))
