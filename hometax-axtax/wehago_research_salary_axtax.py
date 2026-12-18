# -*- coding: utf-8 -*-
"""명령: "연구원 급여 분개" (2026-12-07 사용자 지정, 화면지도 섹션 33)
도화기술 급여 전표(일반전표입력 SABK0102, 적요 '급여등지급')의 연구원 급여 줄을 급여대장 기준으로 맞춘다.
  기준(1~9월 증명): 80900 연구원 급여 / 거래처 연구원 = 그 사람 급여대장 지급액계,
                    80200 직원급여 합 = 지급액계 총합 − 연구원 지급액계.  (회계전표처리 금액과는 비교하지 않음 — 사용자 지정)
  연구원 = 급여대장에서 연구개발비 받는 사람. RESEARCHERS 에 거래처 코드가 있어야 함(없으면 멈춤).
줄은 지우지 않는다: 연구원 줄 = 이미 있는 연구원 계정 줄, 그다음 둘째 80200 줄부터 바꿔 씀. 그래도 모자라면 Insert 키로 줄을 넣음(전표라인삽입).
                    A줄(첫 80200 줄) 금액 = A + 바꿔 쓴 줄(전) − 연구원 합. 끝나면 차변 합 그대로.
사용: python -I wehago_research_salary_axtax.py --month 2026-11 [--firm 도화구조]        점검(읽기만) — 같음/고침/멈춤
      python -I wehago_research_salary_axtax.py --month 2026-01~11 --firm 도화구조     여러 달 한 번에(탭·연결 한 번, 끝에 요약표)
      python -I wehago_research_salary_axtax.py --month 2026-11 --apply  실제 수정(★사람이 '실제 수정' 한 뒤) → 재조회 대조
      python -I wehago_research_salary_axtax.py --selftest               판단 규칙(브라우저 없이)
쓰기는 칸마다 편집칸 값이 지금 값과 같을 때만, Esc 안 씀. 금액은 화면에 자릿수만, 전체 값은 결과 파일에만."""
import sys, os, re, json, time, argparse, calendar, tempfile, datetime, warnings
import openpyxl
from playwright.sync_api import sync_playwright

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import norm, is_login
from dohwa_payroll_check_axtax import nav, download_run, read_down

sys.stdout.reconfigure(encoding="utf-8")
FIRMS = {   # 회사 → (연구원 계정, 계정 칸에 치는 값, {연구원 이름: 일반전표 거래처 코드})
    "도화기술": ("80900", "809", {"김동민": "0000000143"}),   # 1~10월 80900 줄에서 확인
    "도화구조": ("80400", "804", {"김현식": "0000004457", "정광열": "0000003706", "최용준": "0000006555",
                              "김종찬": "0000004316", "김연수": "0000002627"}),   # 1~9월 80400 경상연구급여 줄에서 확인(2026-12-07)
    "피티솔루션": ("80900", "809", {'백병권': '0000000949', '이상헌': '0000000950'}),   # 2026-12-09 일반전표 1~11월 80900 줄에서 확인(급여등지급·연구원 급여 적요)
    "아리씨엠": ("80400", "804", {"서원석": "0000000140"}),   # 2026-12-09 일반전표 1~10월 80400 '연구원 급여' 줄 14개 전부 서원석
}
BY_NAME = {"아리씨엠"}   # 급여대장에 '연구개발비' 항목이 없는 회사 — RESEARCHERS 이름으로 연구원을 가린다
SKIP_REMARK = {"아리씨엠": "대체"}   # 급여 전표 안이지만 급여 분개가 아닌 차변 줄 → 대조에서 뺀다
#                                   (아리씨엠 국고보조 지원금 대체 두 줄, 합 0 — arisem_subsidy_axtax.py 가 넣음)
PAY_DAY_FROM_LIST = {"아리씨엠"}   # 전표 날짜 ≠ 급여 지급일(9월 0923/0926, 10월 1023/1026) →
#                                 급여자료입력 지급일 목록에서 그 달 구분 FG 줄 하나를 쓴다(여럿이면 --pay-day)
FIRM = "도화기술"
ACCT, ACCT_IN, RESEARCHERS = FIRMS[FIRM]
FG = "2"   # 급여자료입력 구분 2.급여+상여 (두 회사 모두 본급여는 이것)
REMARK = "급여등지급"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "연구원분개")
T0 = time.time()


class Stop(Exception):
    pass


def say(s):
    print(f"[{time.time() - T0:4.0f}초] {s}", flush=True)


def d(v):
    return f"{len(str(abs(int(v))))}자리"


# ---------- 판단 (브라우저 없음) ----------
def plan(rows, idx, pay):
    """rows=그리드 줄(전체), idx=급여 전표 차변 줄 번호들(순서대로), pay={이름: {항목: 금액}}.
    → (상태, 연구원들, 할 일[(줄, 칸, 지금, 새 값)], 설명). 상태: 같음 / 고침 / 멈춤
    연구원마다 ACCT 줄 하나(거래처=그 사람, 금액=지급액계), 80200 합 = 총합 − 연구원 합."""
    res = [n for n, x in pay.items() if x.get("연구개발비")]
    if not res and FIRM in BY_NAME:
        res = [n for n in pay if n in RESEARCHERS]
    if not res:
        return "멈춤", res, [], "연구개발비 받는 사람이 없음 — 사람 확인"
    miss = [n for n in res if n not in RESEARCHERS]
    if miss:
        return "멈춤", res, [], f"{miss} 거래처 코드가 RESEARCHERS 에 없음 — 사람 확인"
    tot = sum(x["지급액계"] for x in pay.values())
    want = {RESEARCHERS[n]: pay[n]["지급액계"] for n in res}
    a = lambda i: int(rows[i].get("mn_bungae1") or 0)
    if sum(a(i) for i in idx) != tot:
        return "멈춤", res, [], "전표 차변 합 ≠ 급여대장 지급액계 총합 — 급여가 전표 뒤에 바뀐 듯, 사람 확인(회계전표처리 다시)"
    bad = [i for i in idx if rows[i]["cd_acctit"] not in ("80200", ACCT)]
    if bad:
        return "멈춤", res, [], f"급여 차변에 80200·{ACCT} 아닌 계정 {[rows[i]['cd_acctit'] for i in bad]} — 사람 확인"
    rR = [i for i in idx if rows[i]["cd_acctit"] == ACCT]
    r2 = [i for i in idx if rows[i]["cd_acctit"] == "80200"]
    s2, kim = sum(a(i) for i in r2), sum(want.values())
    if sorted((rows[i].get("cd_trade"), a(i)) for i in rR) == sorted(want.items()) and s2 == tot - kim:
        return "같음", res, [], f"{ACCT} = 연구원별 지급액계, 80200 = 총합 − 연구원"
    if not r2:
        return "멈춤", res, [], "80200 줄이 없음 — 사람 확인"
    A, pool = r2[0], rR + r2[1:]   # 연구원 줄 후보: 이미 있는 ACCT 줄 먼저, 그다음 둘째 80200 줄부터
    got = {}
    for code in want:   # 그 사람 거래처가 이미 붙은 줄은 그대로 쓴다
        hit = [i for i in pool if rows[i].get("cd_trade") == code and i not in got.values()]
        if hit:
            got[code] = hit[0]
    ins = []   # 바꿔 쓸 줄이 모자란 연구원 — Insert 키로 줄을 넣는다
    for code in want:
        if code not in got:
            free = [i for i in pool if i not in got.values()]
            if free:
                got[code] = free[0]
            else:
                ins.append(code)
    left = [i for i in rR if i not in got.values()]
    if left:
        return "멈춤", res, [], f"연구원 아닌 {ACCT} 줄 {len(left)}개 남음 {[rows[i].get('cd_trade') for i in left]} — 사람 확인"
    todo = []
    for code, B in got.items():
        if rows[B]["cd_acctit"] != ACCT:
            todo.append((B, "cd_acctit", rows[B]["cd_acctit"], ACCT_IN))
        if rows[B].get("cd_trade") != code:
            todo.append((B, "cd_trade", rows[B].get("cd_trade") or "", code))
        if a(B) != want[code]:
            todo.append((B, "mn_bungae1", a(B), want[code]))
    a1 = a(A) + sum(a(B) for B in got.values()) - kim
    if a1 <= 0:
        return "멈춤", res, [], "첫 80200 줄에서 뺄 만큼 금액이 안 됨 — 사람 확인"
    if a1 != a(A):
        todo.append((A, "mn_bungae1", a(A), a1))
    todo += [(None, "insert", code, want[code]) for code in ins]   # 칸 고치기 뒤에 넣는다(줄 번호가 안 밀리게)
    return "고침", res, todo, f"A줄 {A}·연구원 줄 {sorted(got.values())}" + (f"·줄 넣기 {len(ins)}개" if ins else "")


def selftest():
    def R(acct, amt, trade=None):
        return {"cd_acctit": acct, "mn_bungae1": amt, "cd_trade": trade}
    pay = {"김동민": {"지급액계": 30, "연구개발비": 5}, "갑": {"지급액계": 70, "연구개발비": 0}}
    # 11월 꼴: 80200 여러 줄 → 둘째 줄을 80900 으로
    rows = [R("80200", 50), R("80200", 20), R("80200", 30)]
    st, who, todo, _ = plan(rows, [0, 1, 2], pay)
    assert st == "고침" and todo == [(1, "cd_acctit", "80200", "809"), (1, "cd_trade", "", "0000000143"), (1, "mn_bungae1", 20, 30), (0, "mn_bungae1", 50, 40)], todo
    # 10월 꼴: 80900 금액만 틀림
    rows = [R("80200", 60), R("80900", 10, "0000000143"), R("80200", 30)]
    st, _, todo, _ = plan(rows, [0, 1, 2], pay)
    assert st == "고침" and todo == [(1, "mn_bungae1", 10, 30), (0, "mn_bungae1", 60, 40)], todo
    # 1~9월 꼴: 맞음
    rows = [R("80200", 70), R("80900", 30, "0000000143")]
    assert plan(rows, [0, 1], pay)[0] == "같음"
    # 80200 한 줄뿐 → 연구원 줄을 넣고 80200 을 줄임
    assert plan([R("80200", 100)], [0], pay)[2] == [(0, "mn_bungae1", 100, 70), (None, "insert", "0000000143", 30)]
    # 합이 급여대장과 다름 → 멈춤
    assert plan([R("80200", 99), R("80200", 2)], [0, 1], pay)[0] == "멈춤"
    # 아리씨엠 꼴: 급여 전표에 지원금 대체 두 줄(합 0)이 섞여 있으면 급여 분개에서 뺀다(SKIP_REMARK)
    global FIRM
    keep_firm = FIRM
    try:
        FIRM = "아리씨엠"
        S = lambda acct, amt, rm: {"da_date": "20260923", "no_acct": "10", "ty_gubn": "3",
                                   "cd_acctit": acct, "mn_bungae1": amt, "nm_remark": rm}
        rows = [S("80200", 70, REMARK), S("80400", 30, REMARK),
                S("80500", 20, "서원석 연구개발인건비 지원금대체"), S("80400", -20, "서원석 연구개발인건비 지원금대체")]
        assert pay_slip(rows, 2026, 9, 100) == ("0923", [0, 1]), pay_slip(rows, 2026, 9, 100)
    finally:
        FIRM = keep_firm
    # 연구원 2명 → 멈춤
    assert plan([R("80200", 100)], [0], {**pay, "을": {"지급액계": 0, "연구개발비": 1}})[0] == "멈춤"
    # 도화구조 꼴: 연구원 2명, 80400 한 줄(거래처 없음) + 80200 여러 줄 → 80400 줄·둘째 80200 줄을 연구원 줄로
    global ACCT, ACCT_IN, RESEARCHERS
    keep = (ACCT, ACCT_IN, RESEARCHERS)
    ACCT, ACCT_IN, RESEARCHERS = "80400", "804", {"갑": "G", "을": "E"}
    pay2 = {"갑": {"지급액계": 30, "연구개발비": 1}, "을": {"지급액계": 20, "연구개발비": 1}, "병": {"지급액계": 50}}
    rows = [R("80200", 55), R("80400", 25), R("80200", 10), R("80200", 10)]
    st, _, todo, _ = plan(rows, [0, 1, 2, 3], pay2)
    assert st == "고침" and todo == [(1, "cd_trade", "", "G"), (1, "mn_bungae1", 25, 30), (2, "cd_acctit", "80200", "804"), (2, "cd_trade", "", "E"),
                                    (2, "mn_bungae1", 10, 20), (0, "mn_bungae1", 55, 40)], todo
    assert plan([R("80200", 40), R("80400", 30, "G"), R("80400", 20, "E"), R("80200", 10)], [0, 1, 2, 3], pay2)[0] == "같음"
    st, _, todo, _ = plan([R("80200", 50), R("80400", 50)], [0, 1], pay2)   # 10월 꼴: 줄 모자람 → 넣기
    assert st == "고침" and todo == [(1, "cd_trade", "", "G"), (1, "mn_bungae1", 50, 30), (None, "insert", "E", 20)], todo
    ACCT, ACCT_IN, RESEARCHERS = keep
    print("selftest 통과 (10가지)")


# ---------- 위하고 ----------
def biz_no():
    hits = sorted({re.sub(r"\D", "", str(r[3] or "")) for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)
                   if FIRM in norm(r[2] or "")})
    if len(hits) != 1 or len(hits[0]) != 10:
        raise Stop(f"명단에서 {FIRM} 사업자번호 {hits}")
    return hits[0]


def firm_tab(c, kind):
    """열린 SmartA 탭(kind='account'|'humanresource') 중 FIRM 것 하나. 없으면 위하고 메인에서 카드 버튼으로 연다(열림이 20초 넘게 걸림)."""
    tabs = [x for x in c.pages if f"smarta.wehago.com/#/smarta/{kind}" in x.url and FIRM in x.locator("body").inner_text()[:3000]]
    if len(tabs) == 1:
        return tabs[0], False
    if len(tabs) > 1:
        raise Stop(f"{FIRM} {kind} 탭이 {len(tabs)}개 — 하나만 두세요")
    mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1:
        raise Stop(f"위하고 메인 탭 {len(mains)}개")
    main = mains[0]
    if is_login(main):
        raise Stop("위하고 로그인 화면 — 사람이 로그인")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
    from wehago_card_cash_match_axtax import pick_quick
    btns = pick_quick(main, {"account": "회계", "humanresource": "급여"}[kind], FIRM)
    if btns.count() != 1:
        raise Stop(f"검색 결과 버튼 {btns.count()}개 — 사람 확인")
    with c.expect_page(timeout=90000) as np:
        btns.first.click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa) or FIRM not in sa.locator("body").inner_text()[:3000]:
        raise Stop("SmartA 가 로그인 화면이거나 다른 회사")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    return sa, True


def read_pay(c, y, m, day):
    """급여 SmartA → 급여자료입력(귀속 m월, 지급일 day, 구분 FG) 엑셀 → {이름: {항목: 금액}}."""
    sa, new = firm_tab(c, "humanresource")
    if not re.search(r"/SW[A-Z]{2}\d{4}\?", sa.url):   # 메뉴 첫 화면 — 메뉴로 한 번 들어가야 nav(주소 바꾸기)가 된다
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSA0106").first.click(); sa.wait_for_timeout(5000)
    nav(sa, "SWSA0101")
    with tempfile.TemporaryDirectory() as tmp:
        f, _ = download_run(sa, y, m, day, FG, tmp)
        return read_down(f)


def show_period(sa, a_md, b_md):
    """일반전표입력 '기간' → 기간 칸 2개 MMDD → 조회 → 그리드 줄. (월별 칸은 글자가 안 들어가고 화살표는 다른 달이 조회됨 — 화면지도 33)"""
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1000)
    boxes = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^\d{4}\.")))
    if boxes.count() != 2:
        raise Stop(f"기간 칸 {boxes.count()}개")
    for k, md in enumerate((a_md, b_md)):
        boxes.nth(k).click(); sa.wait_for_timeout(400)
        sa.keyboard.type(md, delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(500)
    got = [re.sub(r"\D", "", t.strip().splitlines()[0])[4:] for t in boxes.all_inner_texts()]
    if got != [a_md, b_md]:
        raise Stop(f"기간 칸이 {got} — {a_md}~{b_md} 아님")
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    sa.wait_for_timeout(3500)
    return sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")


def open_slip(c):
    sa, new = firm_tab(c, "account")
    m = re.search(r"/account/([A-Z]{4}\d{4})", sa.url)
    if m and m.group(1) != "SABK0102":
        sa.evaluate(f"() => {{ location.hash = location.hash.replace('{m.group(1)}', 'SABK0102'); }}"); sa.wait_for_timeout(6000)
    elif not m:   # 메뉴 첫 화면
        sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#SABK0102").filter(visible=True).first.click(); sa.wait_for_timeout(6000)
    if "SABK0102" not in sa.url:
        raise Stop("일반전표입력으로 못 옮김")
    return sa


def pay_slip(rows, y, m, tot=None, no=None):
    """그 달 급여 전표(적요 REMARK 인 줄이 있는 전표) → (지급일 MMDD, 차변 줄 번호들 — 적요 무관, 도화구조 연구원 줄은 적요 '연구원 급여').
    여러 개(도화구조: 본급여 + 추급·월말 전표)면 tot(급여대장 총합)과 차변 합이 같은 하나. tot 없으면 차변 합이 가장 큰 것(지급일만 쓸 때).
    SKIP_REMARK 가 있는 회사는 그 글자가 든 적요 줄을 뺀다(아리씨엠 지원금 대체 — 급여 분개가 아님)."""
    keys = sorted({(str(r["da_date"]), r["no_acct"]) for r in rows if r.get("nm_remark") == REMARK and str(r.get("da_date", "")).startswith(f"{y}{m:02d}")})
    if not keys:
        raise Stop(f"{y}-{m:02d} 급여 전표 없음 — 먼저 회계전표처리")
    skip = SKIP_REMARK.get(FIRM)
    sel = lambda k: [i for i, r in enumerate(rows) if str(r.get("da_date")) == k[0] and r.get("no_acct") == k[1] and str(r.get("ty_gubn")) == "3"
                     and not (skip and skip in str(r.get("nm_remark") or ""))]
    amt = lambda k: sum(int(rows[i].get("mn_bungae1") or 0) for i in sel(k))
    if no is not None:   # 고치는 중(차변 합이 잠깐 다름) — 전표 번호로
        k = [k for k in keys if k[1] == no]
        if len(k) != 1:
            raise Stop(f"전표 번호 {no} 가 {len(k)}개")
        k = k[0]
    elif tot is None:
        k = max(keys, key=amt)
    else:
        hit = [k for k in keys if amt(k) == tot]
        if len(hit) != 1:
            info = [(k[1], sorted({rows[i]["cd_acctit"] for i in sel(k)}), d(amt(k) - tot) + (" 많음" if amt(k) > tot else " 적음")) for k in keys]
            raise Stop(f"{y}-{m:02d} 급여 전표 {len(keys)}개 중 차변 합이 급여대장 총합과 같은 것 {len(hit)}개 — 사람 확인. 전표별(번호, 차변 계정, 총합과 차이) {info}")
        k = hit[0]
    return k[0][4:], sel(k)


def edit(sa, i, col, old, new):
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: '{col}'}}); }}"); sa.wait_for_timeout(600)
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(600)
    el = sa.evaluate("() => { const e = document.activeElement; return {tag: e.tagName, v: e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null}; }")
    if el["tag"] != "INPUT" or str(el["v"] or "").replace(",", "").strip() != str(old):
        sa.evaluate("() => Grids.getActiveGrid().cancel()")
        raise Stop(f"{i}번 줄 {col} 편집칸 값이 지금 값과 다름 — 안 쓰고 멈춤")
    sa.evaluate("() => document.activeElement.select()")
    sa.keyboard.press("Backspace"); sa.keyboard.insert_text(str(new)); sa.wait_for_timeout(1500)   # 계정·거래처는 추천 목록이 뜬 뒤 Enter
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
    dl = [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl:
        raise Stop(f"창이 뜸 {dl} — 사람 확인")


def insert_line(sa, rows, idx, code, amt, acct_in=None, remark=None):
    """급여 전표 마지막 차변 줄 다음 줄에서 Insert(전표라인삽입) → 새 줄에 구분3·계정·거래처·금액·적요.
    금액 넣을 때 POST line/ 으로 저장된다(화면지도 33-2, 2026-12-07 도화구조 10월 확인).
    acct_in·remark 를 주면 그 계정·적요로 (지원금 대체 분개 — arisem_subsidy_axtax)."""
    at = idx[-1] + 1
    if at >= len(rows) or rows[at].get("no_acct") != rows[idx[0]]["no_acct"]:
        raise Stop("차변 줄 다음이 같은 전표 줄이 아님 — 줄 넣을 자리 없음, 사람 확인")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
    sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
    dl = [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl:
        raise Stop(f"Insert 뒤 창 {dl} — 사람 확인")
    g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
    if new != [at] or g[at].get("no_acct") != rows[idx[0]]["no_acct"]:
        raise Stop(f"새 줄 위치 {new} — {at} 아님 (저장 안 된 빈 줄은 재조회하면 사라짐)")
    for col, val in (("ty_gubn", "3"), ("cd_acctit", acct_in or ACCT_IN), ("cd_trade", code), ("mn_bungae1", amt), ("nm_remark", remark or REMARK)):
        old = ""
        if col == "mn_bungae1":   # 전표 차대가 안 맞으면 위하고가 새 줄 금액을 차액으로 미리 채움(2026-12-09 도화구조 11월 추급 전표) — 같을 때만 그대로 확정
            cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({at})").get("mn_bungae1") or "").replace(",", "")
            if cur not in ("", "0"):
                if cur != str(amt):
                    raise Stop("새 줄 금액이 미리 채워졌는데 넣을 금액과 다름 — 사람 확인")
                old = cur
        elif col == "cd_trade":   # 계정을 넣으면 위하고가 앞 줄 거래처를 미리 채움(2026-12-09 아리씨엠 80500) — 같으면 건너뜀
            cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({at})").get("cd_trade") or "")
            if cur == str(val):
                continue
            old = cur
        edit(sa, at, col, old, val)


def months_of(arg):
    """'2026-11' 또는 '2026-01~11' → [(2026, 1), ...]"""
    y, rest = arg.split("-", 1)
    a, _, b = rest.partition("~")
    return [(int(y), m) for m in range(int(a), int(b or a) + 1)]


def run_month(c, sa, y, m, apply, log, pay_day=None):
    """한 달: 점검(→ apply 면 고치기·재조회). 돌려줌: 상태 글자.
    pay_day: 급여자료입력 지급일이 전표 날짜와 다른 회사(아리씨엠 — 2026-10 전표 23일·지급일 26일)에 쓴다."""
    last = calendar.monthrange(y, m)[1]
    sa.bring_to_front()
    rows = show_period(sa, f"{m:02d}01", f"{m:02d}{last}")
    md, idx = pay_slip(rows, y, m)
    pay = read_pay(c, y, m, pay_day or (None if FIRM in PAY_DAY_FROM_LIST else int(md[2:])))
    tot = sum(x["지급액계"] for x in pay.values())
    log(f"급여대장 {len(pay)}명, 연구개발비 받는 사람 {[n for n, x in pay.items() if x.get('연구개발비')]}")
    sa.bring_to_front()
    md, idx = pay_slip(rows, y, m, tot)
    log(f"급여 전표 {m}-{md[2:]} 차변 {len(idx)}줄 {[rows[i]['cd_acctit'] for i in idx]}")
    st, who, todo, why = plan(rows, idx, pay)
    log(f"판단: {st} — {why}")
    name = {v: k for k, v in RESEARCHERS.items()}
    for i, col, old, new in todo:
        if col == "insert":
            log(f"  줄 넣기: {ACCT} · {name.get(old, old)} · {d(new)}", secret=f"({new})")
        elif col == "mn_bungae1":
            hint = ""
            who_ = name.get(rows[i].get("cd_trade"))   # 연구원 줄 금액만 다르면, 차이와 같은 급여 항목을 알려 준다(사람 확인 돕기)
            if who_ and rows[i]["cd_acctit"] == ACCT:
                hint = f" (차이 {d(new - old)}, 같은 금액 항목 {[k for k, v in pay[who_].items() if k[0] != '_' and v == abs(new - old)] or '없음'})"
            log(f"  {i}번 줄 {col}: {d(old)} → {d(new)}{hint}", secret=f"({old} → {new})")
        else:
            log(f"  {i}번 줄 {col}: {old} → {new}")
    if st != "고침" or not apply:
        return st
    no = rows[idx[0]]["no_acct"]
    rows = show_period(sa, md, md)   # 하루치로 다시 띄워 줄 번호 고정
    _, idx = pay_slip(rows, y, m, tot)
    st, who, todo, why = plan(rows, idx, pay)
    if st != "고침":
        raise Stop(f"다시 띄우니 판단이 {st} — 멈춤")
    for i, col, old, new in todo:
        if col == "insert":
            insert_line(sa, rows, idx, old, new)
            rows = show_period(sa, md, md)
            _, idx = pay_slip(rows, y, m, no=no)
            if [i for i in idx if rows[i]["cd_acctit"] == ACCT and rows[i].get("cd_trade") == old and int(rows[i].get("mn_bungae1") or 0) == new] == []:
                raise Stop(f"넣은 줄({name.get(old, old)})이 재조회에 없음 — 사람 확인")
            log(f"  줄 넣음 {name.get(old, old)}")
        else:
            edit(sa, i, col, old, new)
            log(f"  고침 {i}번 줄 {col}")
    rows = show_period(sa, md, md)
    _, idx = pay_slip(rows, y, m, tot)
    st, _, _, why = plan(rows, idx, pay)
    bal = [sum(int(r.get(k) or 0) for r in rows if r.get("no_acct") == rows[idx[0]]["no_acct"]) for k in ("mn_bungae1", "mn_bungae2")]
    log(f"재조회: {st} — {why} | 전표 차대 같음 {bal[0] == bal[1]}")
    if st != "같음" or bal[0] != bal[1]:
        raise Stop("재조회가 기준과 다름 — 사람 확인")
    return "고침→같음"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM (급여 귀속월 = 전표 달)")
    ap.add_argument("--firm", default="도화기술", choices=list(FIRMS))
    ap.add_argument("--apply", action="store_true", help="실제 수정 (사람이 '실제 수정' 한 뒤에만)")
    ap.add_argument("--pay-day", type=int, help="급여자료입력 지급일(DD) — 전표 날짜와 다를 때만(아리씨엠). 한 달씩 돌릴 때 쓴다")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    global FIRM, ACCT, ACCT_IN, RESEARCHERS
    FIRM = a.firm
    ACCT, ACCT_IN, RESEARCHERS = FIRMS[FIRM]
    months = months_of(a.month)
    os.makedirs(OUT, exist_ok=True)
    tag = f"{months[0][0]}{months[0][1]:02d}" + (f"-{months[-1][1]:02d}" if len(months) > 1 else "")
    logf = open(os.path.join(OUT, f"결과_{FIRM}_{tag}_{datetime.datetime.now():%m%d_%H%M}.txt"), "w", encoding="utf-8")
    log = lambda s, secret="": (say(s), logf.write(s + (" " + secret if secret else "") + "\n"), logf.flush())
    log(f"{FIRM} {a.month} 연구원 급여 분개 — {'실제 수정' if a.apply else '점검(읽기만)'}")
    summary = []
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        sa = open_slip(c)
        for y, m in months:
            log(f"===== {y}-{m:02d}")
            try:
                try:
                    st = run_month(c, sa, y, m, a.apply, log, a.pay_day)
                except Stop:
                    raise
                except Exception as e:   # 여러 달 돌릴 때 급여대장 엑셀 내려받기가 가끔 임시파일 ENOENT (2026-12-07 9월) — 읽기만일 때 한 번 더
                    if a.apply:
                        raise Stop(f"예상 못 한 오류 {str(e).splitlines()[0][:100]}")
                    log(f"오류 — {str(e).splitlines()[0][:100]} → 한 번 더")
                    time.sleep(3)
                    st = run_month(c, sa, y, m, a.apply, log, a.pay_day)
            except Stop as e:
                st = "멈춤"
                log(f"멈춤 — {e}")
                if a.apply:   # 쓰다가 멈추면 다음 달로 가지 않는다
                    summary.append((m, st)); break
            summary.append((m, st))
            time.sleep(2)
    log("요약: " + " / ".join(f"{m}월 {st}" for m, st in summary))
    if any(st == "고침" for _, st in summary):
        log("→ 고칠 것 있음. 사람이 '실제 수정' 하면 그 달만 --apply")
    if any(st == "멈춤" for _, st in summary):
        sys.exit(1)


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        say(f"멈춤 — {e}"); sys.exit(1)
