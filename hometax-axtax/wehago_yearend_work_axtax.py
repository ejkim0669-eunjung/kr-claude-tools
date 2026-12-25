# -*- coding: utf-8 -*-
"""명령: "연말정산 작업" (2026-12-22, 화면지도 섹션 67)
2025 귀속 연말정산을 어떻게 했는지 읽어(--review 2025) 같은 순서로 2026 귀속을 진행한다.

단계 (2025 귀속 읽어서 정한 순서 — 화면지도 67):
  ① 연말정산 근로소득원천징수영수증(SWYM0101) '연말' 탭 사원 = 급여자료입력 사원 → 없으면 전사원불러오기 (★쓰기)
  ② 국세청 연말정산 간소화입력(SWYM0112) 사원별 간소화/간편제출 PDF 업로드 — ★사람(파일·PDF 암호는 사람이 다룸)
  ③ 연말 탭 사원별 공제 칸 채워졌는지·종전근무지(SWYM0105) — 읽기만, 빠진 사원은 '요청' 칸
  ④ 마감 — ★사람(이 스크립트는 누르지 않음)
한미식품(사업자번호 HANMI)은 저절로 '한미' 판정: 보험료는 급여 공제액 그대로·퇴사자 중도정산·연장근로 비과세 확인, 입력은 작년에 한미 쪽 계정[짐작](화면지도 67 '한미').
2025 귀속에서 읽은 공통 방식: 연말 탭 정산년월 2026.01~02, 사원 거의 모두 '간소화' PDF(간편제출 0), 보험료 업로드설정 켬 → 보험료 = 간소화 금액,
  PDF 없는 사원(1인 회사 대표 등)은 보험료만, 사원별 마감 + 총마감, 접수일 2월 말.

모드:
  python -I wehago_yearend_work_axtax.py --review 2025 [--rows 3 7]    작년 방식 읽기(머리 연도를 2025로 바꿨다가 끝에 되돌림) → 바탕화면\\연말정산 작업\\검토_2025귀속_날짜.xlsx
  python -I wehago_yearend_work_axtax.py [--rows ...]                  2026 귀속 미리보기(dry) — 회사별 할 일·사원별 빠진 자료 엑셀
  python -I wehago_yearend_work_axtax.py --rows N --apply              ★'실제' 승인 뒤: ① 전사원불러오기만(연말 탭 사원 0명일 때)
읽기에서 누르는 것: 메뉴 링크·탭(연말/총괄/중도)·'조회'. Esc·사원불러오기·마감·재계산 안 누름.
화면에는 금액·이름을 찍지 않는다(엑셀에만). 플레이모도클럽·정자점 제외.
"""
import sys, os, re, time, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import PatternFill, Font
from playwright.sync_api import sync_playwright
from axtax_common import CDP, DESKTOP, Fail, Laps, wehago_main, is_login, rest
from wehago_yearend_check_axtax import LIST, TARGET, load_zero_employee_firms, _match_zero, close_popups

sys.stdout.reconfigure(encoding="utf-8")
Y_NOW = 2026
EXCLUDE = ("플레이모도",)
OUT_DIR = os.path.join(DESKTOP, "연말정산 작업")
# 공제 칸(SWYM0101 연말 탭 search grp1) → 엑셀 머리
DEDUCT = [("sum_insure", "보험료"), ("sum_heth", "의료비"), ("sum_edutax", "교육비"), ("sum_card", "신용카드"),
          ("sum_gift", "기부금"), ("sum_house", "주택자금"), ("sum_pension", "연금저축"), ("sum_monrent", "월세"),
          ("sum_etc", "기타공제"), ("sum_reduce", "세액감면")]
# 한미식품: 사업자번호로 고름. 작업 방식이 달라 판정·요청 문구를 따로 둔다(화면지도 67 '한미').
# 2025 귀속 읽어서 확인한 차이(2026-12-22, 화면지도 67): 보험료 = 급여 공제액(yn_insure 0, 일반은 간소화 금액 1),
# 퇴사자 중도정산 많음(중도 8명), 생산직 연장근로 비과세(yn_overwork), 사원 정보를 우리 사무실과 다른 계정이 고침(한미 담당자 짐작).
HANMI = {"biz": {"3018613891"}, "name": "한미",
         "request": "한미 인사 담당자에게 사원별 간소화 PDF 묶음(작년 연말 16명 중 13명 PDF) — 작년엔 한미 쪽 계정이 입력[짐작], 누가 입력할지 먼저 확인"}


def load_targets(rows):
    """연말정산 진행 현황과 같은 대상(원천신고대상 매월/반기, 연간 인원 0 제외) − 플레이모도."""
    zero = load_zero_employee_firms()
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        name = str(r[2] or "").strip()
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if str(r[11] or "").strip() not in TARGET or (rows and i not in rows) or len(biz) != 10:
            continue
        if any(x in name for x in EXCLUDE):
            print(f"[명단 {i}번] 제외(플레이모도)"); continue
        if _match_zero(name, zero):
            continue
        out.append((i, name, biz))
    return out


# ── 화면 ─────────────────────────────────────────────
def open_pay(c, main, biz):
    """검색 → '급여' 카드(같은 번호 여럿이면 '원천신고' 꼬리표) → SmartA 새 탭. (sa, None) 또는 (None, 이유)."""
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = []
    for i in range(cards.count()):
        t = re.sub(r"\s+", " ", cards.nth(i).inner_text())
        mm = re.search(r"(\d{3})-(\d{2})-(\d{5})", t)
        if mm and "".join(mm.groups()) == biz and not t.lstrip().startswith("[XXX]") and "사용안함" not in t:
            ok.append((cards.nth(i), t))
    if len(ok) > 1:
        ok = [x for x in ok if "원천신고" in x[1]]
    if len(ok) != 1:
        return None, f"검색 결과 맞는 회사 {len(ok)}개"
    with c.expect_page(timeout=30000) as np:
        ok[0][0].locator("button.btn_quick", has_text="급여").click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    sa._got = []
    sa.on("response", lambda r: sa._got.append(r) if "/swym01" in r.url else None)
    return sa, None


def year_btn(sa):
    return sa.locator("button.ls_roundselect_btn:visible").first


def hr_year(sa, y):
    """머리 연도(인사연도) 버튼을 y 로 — SmartA 홈에서만 눌림. 목록에 y 가 없으면 None. 반환 = 바꾸기 전 글자.
    ★연도는 회사마다 저장된다(2026-12-22 확인: 바꾸고 탭을 닫으면 다음에 그 연도로 열림) → 반드시 되돌릴 것."""
    yb = year_btn(sa)
    old = yb.inner_text().strip()
    if old == str(y):
        return old
    yb.click(); sa.wait_for_timeout(1500)
    li = sa.locator("li:visible").filter(has_text=re.compile(rf"^\s*{y}\s*$"))
    if not li.count():
        yb.click(force=True); sa.wait_for_timeout(800)
        return None
    li.first.click(); sa.wait_for_timeout(5000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    if yb.inner_text().strip() != str(y):
        raise Fail(f"머리 연도를 {y} 로 못 바꿈")
    return old


def home(sa):
    sa.mouse.click(29, 97); sa.wait_for_timeout(4000)


def go(sa, sid):
    """menu_1 아래 화면. 화면 안에선 메뉴가 사라지므로 먼저 '뒤로'."""
    if not sa.locator("a#menu_1:visible").count():
        sa.go_back(); sa.wait_for_timeout(2500)
    sa.locator("a#menu_1").click(); sa.wait_for_timeout(1500)
    sa.locator(f"a#{sid}.text_link:visible").first.click(); sa.wait_for_timeout(6000)
    bad = close_popups(sa)
    if bad:
        raise Fail(f"{sid} 모르는 창: {bad}")
    if sid.lower() not in sa.url.lower():
        raise Fail(f"{sid} 화면이 안 열림")


def last_json(sa, part):
    for r in reversed(sa._got):
        if part in r.url:
            try:
                return r.json(), r.url
            except Exception:
                pass
    raise Fail(f"응답 없음 ({part})")


def tab(sa, name):
    sa._got.clear()
    sa.get_by_role("button", name=name, exact=True).first.click(); sa.wait_for_timeout(3500)
    bad = close_popups(sa)
    if bad:
        raise Fail(f"{name} 탭 모르는 창: {bad}")
    s, u = last_json(sa, "/swym0101/emplist/summary/")
    e, _ = last_json(sa, "/swym0101/emplist/search/")
    return s, u, e


def nz(v):
    return isinstance(v, (int, float)) and abs(v) > 0


def read_firm(sa, y):
    """간소화입력·원천징수영수증(연말·총괄·중도)·종전근무지 읽기 → dict. 이름은 엑셀용, 주민번호·PDF 암호는 담지 않음."""
    years = year_btn(sa).inner_text().strip()
    if years != str(y):
        raise Fail(f"머리 연도 {years} ≠ {y}")
    d = {}
    go(sa, "SWYM0112")
    try:
        d["보험업로드"] = last_json(sa, "/swym0112/input/insur/upload/")[0].get("yn_upload")
    except Fail:
        d["보험업로드"] = None
    sa._got.clear()
    sa.get_by_role("button", name="조회", exact=True).first.click(); sa.wait_for_timeout(5000)
    bad = close_popups(sa)
    if bad:
        raise Fail(f"간소화 조회 모르는 창: {bad}")
    pdf, _ = last_json(sa, "/swym0112/getdata/get_emp_list/")
    d["pdf"] = {str(x.get("cd_emp")): {"구분": x.get("mod1") or "", "파일": bool(x.get("file_path")), "재업로드": str(x.get("yn_reupload")) == "1",
                                       "이름": x.get("nm_krname") or ""} for x in (pdf or [])}
    go(sa, "SWYM0101")
    for t, key in (("연말", "ye"), ("총괄", "tot"), ("중도", "mid")):
        s, u, e = tab(sa, t)
        m = re.search(r"ym_settle_start=(\d{6})&ym_settle_end=(\d{6})", u)
        g2 = e.get("grp2") or {}
        emps = []
        for x in e.get("grp1") or []:
            emps.append({"사번": str(x.get("cd_emp")), "이름": x.get("nm_krname") or "", "퇴사": (x.get("da_retire") or "")[:8],
                         "마감": str(x.get("fg_close")) == "1", "전자신고": str(x.get("fg_electrpt") or ""),
                         "고친날": (x.get("dt_modify") or "")[:10], "보험간소화": str(x.get("yn_insure")) == "1",
                         "연장비과세": str(x.get("yn_overwork")) == "1", "수정자": x.get("id_modify") or "", "총급여": x.get("sum_sapay") or 0,
                         **{lab: (x.get(k) or 0) for k, lab in DEDUCT}})
        d[key] = {"기간": f"{m.group(1)}~{m.group(2)}" if m else "", "인원": s.get("total_cnt") or 0, "마감인원": s.get("magam_cnt") or 0,
                  "총마감": str(g2.get("yn_close")) == "1", "사원": emps,
                  "결정세액": s.get("total_decitax") or 0, "총급여": s.get("total_totpay") or 0}
    go(sa, "SWYM0105")
    j, _ = last_json(sa, "/swym0105/emplist/")
    d["prev"] = len(j.get("grp1") or [])
    return d


def judge(d, hanmi):
    """회사 한 곳 → (방식 요약, 할 일 목록). 2025 는 '어떻게 했나', 2026 은 '무엇이 남았나'로 읽는다."""
    ye, pdf = d["ye"], d["pdf"]
    n = len(ye["사원"])
    up = {k for k, v in pdf.items() if v["파일"]}
    kinds = sorted({v["구분"] for v in pdf.values() if v["구분"]})
    filled = [e for e in ye["사원"] if any(nz(e[lab]) for _, lab in DEDUCT if lab != "보험료")]   # 보험료는 급여에서 저절로 옴 — 빼고 셈
    nopdf_filled = [e for e in filled if e["사번"] not in up]
    way = [f"연말 탭 {n}명({ye['기간']})", f"PDF {len(up)}명{'(' + '·'.join(kinds) + ')' if kinds else ''}",
           f"보험료 외 공제 {len(filled)}명", f"PDF 없이 보험료 외 공제 {len(nopdf_filled)}명", f"마감 {ye['마감인원']}/{ye['인원']}" + (" 총마감" if ye["총마감"] else ""),
           f"총괄 {d['tot']['인원']}명", f"중도 {d['mid']['인원']}명", f"종전근무지 {d['prev']}명",
           f"보험료 간소화 금액 {sum(1 for e in ye['사원'] if e.get('보험간소화'))}명(업로드설정 {d.get('보험업로드')})",
           f"연장근로 비과세 {sum(1 for e in ye['사원'] if e.get('연장비과세'))}명", f"수정 계정 {len({e.get('수정자') for e in ye['사원']} - {''})}개"]
    todo = []
    if n == 0:
        todo.append("① 전사원불러오기(연말 탭) — ★'실제' 승인 뒤 --apply")
    miss = [e for e in ye["사원"] if e["사번"] not in up and not e["퇴사"]]
    if hanmi:
        if miss:
            todo.append(f"② PDF 없는 사원 {len(miss)}명 — " + HANMI["request"])
        todo.append("③ 한미: 보험료는 급여 공제액 그대로(간소화 보험료로 바꾸지 않음 — 작년 방식), 중도 탭 퇴사자 중도정산·연장근로 비과세 사원 확인")
    elif miss:
        todo.append(f"② 간소화 PDF 받을 사원 {len(miss)}명 — 사람이 업로드(암호는 사람)")
    re_up = [k for k, v in pdf.items() if v["재업로드"]]
    if re_up:
        todo.append(f"② 재업로드 표시 {len(re_up)}명 — 부양가족 추가 뒤 PDF 다시 올리기(사람)")
    if n and ye["마감인원"] < ye["인원"] and not ye["총마감"]:
        todo.append(f"④ 마감 남음 {ye['인원'] - ye['마감인원']}명 — 사람이 확인 후 마감")
    return way, todo


def load_all(sa, log):
    """① 연말 탭 전사원불러오기 — 사원 0명일 때만. 창 글자에 삭제·초기화·덮어 가 있으면 취소."""
    s, u, e = tab(sa, "연말")
    if (s.get("total_cnt") or 0) > 0:
        return f"이미 {s.get('total_cnt')}명 → 안 함"
    s2, _, _ = tab(sa, "총괄")
    s3, _, _ = tab(sa, "중도")
    if (s2.get("total_cnt") or 0) - (s3.get("total_cnt") or 0) > 0:   # '지급명세서 마감해줘'가 총괄에서 이미 불러옴 — 겹치지 않게(중도 퇴사자만 있으면 불러옴)
        return f"총괄 탭에 중도 말고 {s2.get('total_cnt') - (s3.get('total_cnt') or 0)}명 있음 → 안 함"
    s, _, _ = tab(sa, "연말")
    if sa.get_by_role("button", name="마감해제", exact=True).count():
        return "마감 상태 → 안 함"
    sa.get_by_role("button", name="전사원불러오기", exact=True).click(); sa.wait_for_timeout(1500)
    for _ in range(3):
        d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible")
        if not d.count():
            break
        txt = d.last.inner_text()
        log(f"    창: {txt.strip().splitlines()[0][:60]}")
        if re.search(r"삭제|초기화|덮어", txt):
            d.last.get_by_role("button", name="취소", exact=True).click()
            raise Fail("불러오기 창에 삭제·초기화·덮어 — 취소하고 멈춤")
        d.last.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(3000)
    s, _, _ = tab(sa, "연말")
    return f"불러오기 뒤 {s.get('total_cnt') or 0}명"


# ── 엑셀 ─────────────────────────────────────────────
YEL = PatternFill("solid", fgColor="FFF2CC")
B = Font(bold=True)


def save_xlsx(path, y, results, review):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "요약"
    ws.append([f"{y}귀속 연말정산 {'작년 방식 검토' if review else '미리보기(할 일)'} — {datetime.datetime.now():%Y-%m-%d %H:%M}"])
    ws.append(["명단", "상호", "구분", "결과", "방식(읽은 값)", "할 일", "결정세액(화면 요약)", "총급여(화면 요약)"])
    for c in ws[2]:
        c.font = B
    sh = wb.create_sheet("사원별")
    sh.append(["명단", "상호", "사번", "이름", "퇴사", "PDF", "PDF구분", "재업로드", "마감", "고친날", "보험료 간소화", "총급여"] + [lab for _, lab in DEDUCT] + ["빠진 것"])
    for c in sh[1]:
        c.font = B
    rq = wb.create_sheet("요청자료")
    rq.append(["명단", "상호", "사원", "요청할 자료"])
    for c in rq[1]:
        c.font = B
    for idx, name, kind, status, d, way, todo in results:
        ws.append([idx, name, kind, status, " / ".join(way), "\n".join(todo),
                   d["ye"]["결정세액"] if d else None, d["ye"]["총급여"] if d else None])
        if todo:
            ws.cell(ws.max_row, 6).fill = YEL
        if not d:
            continue
        for e in d["ye"]["사원"]:
            p = d["pdf"].get(e["사번"], {})
            miss = []
            if not p.get("파일") and not e["퇴사"]:
                miss.append("간소화 PDF")
            if not any(nz(e[lab]) for _, lab in DEDUCT if lab != "보험료"):
                miss.append("보험료 외 공제 없음")
            sh.append([idx, name, e["사번"], e["이름"], e["퇴사"], "O" if p.get("파일") else "", p.get("구분", ""), "O" if p.get("재업로드") else "",
                       "O" if e["마감"] else "", e["고친날"], "O" if e.get("보험간소화") else "", e["총급여"]] + [e[lab] for _, lab in DEDUCT] + [", ".join(miss)])
            if miss and not review:
                sh.cell(sh.max_row, sh.max_column).fill = YEL
                rq.append([idx, name, e["이름"], ("회사 공제자료(한미 방식)" if kind == "한미" else "국세청 간소화 PDF(홈택스 연말정산간소화 → 한 번에 내려받기)")
])
    for w, col in ((6, "A"), (22, "B"), (8, "C"), (10, "D"), (90, "E"), (60, "F"), (16, "G"), (16, "H")):
        ws.column_dimensions[col].width = w
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)


def recheck(path, results):
    """저장본을 다시 열어 회사 수·사원 수가 읽은 값과 같은지."""
    wb = openpyxl.load_workbook(path, read_only=True)
    a = wb["요약"].max_row - 2
    b = wb["사원별"].max_row - 1
    want_b = sum(len(r[4]["ye"]["사원"]) for r in results if r[4])
    wb.close()
    return a == len(results) and b == want_b, f"재검사 요약 {a}/{len(results)}곳 · 사원 {b}/{want_b}명"


def selftest():
    d = {"ye": {"사원": [{"사번": "1", "이름": "가", "퇴사": "", "마감": True, **{l: 0 for _, l in DEDUCT}},
                         {"사번": "2", "이름": "나", "퇴사": "", "마감": False, **{l: (5 if l == "신용카드" else 0) for _, l in DEDUCT}}],
                "기간": "202701~202702", "인원": 2, "마감인원": 1, "총마감": False, "결정세액": 0, "총급여": 0},
         "pdf": {"2": {"구분": "간소화", "파일": True, "재업로드": False, "이름": "나"}},
         "tot": {"인원": 2}, "mid": {"인원": 0}, "prev": 0}
    way, todo = judge(d, False)
    assert "PDF 1명(간소화)" in way and "PDF 없이 보험료 외 공제 0명" in way, way
    assert any(t.startswith("② 간소화 PDF 받을 사원 1명") for t in todo) and any(t.startswith("④ 마감 남음 1명") for t in todo), todo
    d["ye"]["사원"] = []; d["ye"]["인원"] = 0
    assert judge(d, False)[1][0].startswith("① 전사원불러오기"), judge(d, False)
    way, todo = judge({**d, "ye": {**d["ye"], "사원": [{"사번": "9", "이름": "", "퇴사": "", "마감": False, **{l: 0 for _, l in DEDUCT}}], "인원": 1}}, True)
    assert any(HANMI["request"] in t for t in todo) and any("급여 공제액" in t for t in todo), todo
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--review", type=int, help="작년 방식 읽기: 귀속연도(예 2025)")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--apply", action="store_true", help="★'실제' 승인 뒤: ① 전사원불러오기만")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if a.apply and (a.review or len(a.rows) != 1):
        raise SystemExit("--apply 는 --rows 한 곳만, --review 와 같이 못 씀")
    y = a.review or Y_NOW
    t = Laps()
    targets = load_targets(set(a.rows))
    print(f"대상 {len(targets)}곳 · {y}귀속 · {'검토' if a.review else ('실제 ①' if a.apply else '미리보기')}")
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    path = os.path.join(OUT_DIR, f"{'검토' if a.review else '미리보기'}_{y}귀속_{stamp}.xlsx")
    os.makedirs(OUT_DIR, exist_ok=True)
    logf = open(os.path.join(OUT_DIR, f"기록_{y}_{stamp}.txt"), "w", encoding="utf-8")

    def log(s):
        print(s, flush=True); logf.write(s + "\n"); logf.flush()

    results = []
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_pg = wehago_main(c)
        for pg in c.pages:
            if "smarta.wehago.com" in pg.url:
                pg.close()
        t.lap("준비")
        for idx, name, biz in targets:
            kind = "한미" if biz in HANMI["biz"] else "일반"
            d, way, todo, status = None, [], [], ""
            sa = None
            try:
                sa, why = open_pay(c, main_pg, biz)
                if not sa:
                    status = "확인필요"; todo = [why]
                else:
                    old = hr_year(sa, y)
                    if old is None:
                        status = "연도 없음"; todo = [f"{y} 연도 없음(그해 자료 없음)"]
                    else:
                        try:
                            d = read_firm(sa, y)
                            way, todo = judge(d, kind == "한미")
                            status = "읽음"
                            if a.apply:
                                log(f"  ① {load_all(sa, log)}")
                        finally:
                            if old != str(y):
                                try:
                                    home(sa); hr_year(sa, int(old))
                                except Exception as e:
                                    log(f"  ※ 머리 연도를 {old} 로 못 되돌림 — 사람이 확인: {str(e)[:60]}")
            except SystemExit:
                raise
            except Exception as e:
                status = "확인필요"; todo = ["오류: " + str(e).splitlines()[0][:100]]
            finally:
                if sa:
                    sa.close()
            results.append((idx, name, kind, status, d, way, todo))
            log(f"[명단 {idx}번 {kind}] {status} — {' / '.join(way)} | 할 일 {len(todo)}가지")
            save_xlsx(path, y, results, bool(a.review))
            rest(2, 4)
        t.lap("읽기")
    ok, msg = recheck(path, results)
    log(msg + (" — 같음" if ok else " — ★다름"))
    log(f"저장: {path}")
    log(str(t))
    logf.close()


if __name__ == "__main__":
    main()
