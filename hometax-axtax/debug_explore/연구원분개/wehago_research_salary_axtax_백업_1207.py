# -*- coding: utf-8 -*-
"""명령: "연구원 급여 분개" (2026-12-07 사용자 지정, 화면지도 섹션 33)
도화기술 급여 전표(일반전표입력 SABK0102, 적요 '급여등지급')의 연구원 급여 줄을 급여대장 기준으로 맞춘다.
  기준(1~9월 증명): 80900 연구원 급여 / 거래처 연구원 = 그 사람 급여대장 지급액계,
                    80200 직원급여 합 = 지급액계 총합 − 연구원 지급액계.  (회계전표처리 금액과는 비교하지 않음 — 사용자 지정)
  연구원 = 급여대장에서 연구개발비 받는 사람. RESEARCHERS 에 거래처 코드가 있어야 함(없으면 멈춤).
줄은 지우지 않는다: B줄(이미 있는 80900 줄, 없으면 둘째 80200 줄) = 80900·연구원 거래처·지급액계,
                    A줄(첫 80200 줄) 금액 = A + B(전) − 연구원 지급액계. 차변 합 그대로.
사용: python -I wehago_research_salary_axtax.py --month 2026-11          점검(읽기만) — 같음/고칠 것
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
}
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
    for code in want:
        if code not in got:
            free = [i for i in pool if i not in got.values()]
            if not free:
                return "멈춤", res, [], f"연구원 {len(want)}명인데 바꿔 쓸 줄이 {len(pool)}개뿐 — 줄 추가가 필요(이 스크립트는 줄을 만들지 않음), 사람 확인"
            got[code] = free[0]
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
    return "고침", res, todo, f"A줄 {A}·연구원 줄 {sorted(got.values())}"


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
    # 80200 한 줄뿐 → 멈춤 (줄 추가 안 함)
    assert plan([R("80200", 100)], [0], pay)[0] == "멈춤"
    # 합이 급여대장과 다름 → 멈춤
    assert plan([R("80200", 99), R("80200", 2)], [0, 1], pay)[0] == "멈춤"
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
    assert plan([R("80200", 50), R("80400", 50)], [0, 1], pay2)[0] == "멈춤"   # 10월 꼴: 줄 모자람
    ACCT, ACCT_IN, RESEARCHERS = keep
    print("selftest 통과 (9가지)")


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
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
    btns = main.locator("button.btn_quick:visible", has_text={"account": "회계", "humanresource": "급여"}[kind])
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


def pay_slip(rows, y, m, tot=None):
    """그 달 급여 전표(적요 REMARK 인 줄이 있는 전표) → (지급일 MMDD, 차변 줄 번호들 — 적요 무관, 도화구조 연구원 줄은 적요 '연구원 급여').
    여러 개(도화구조: 본급여 + 추급·월말 전표)면 tot(급여대장 총합)과 차변 합이 같은 하나. tot 없으면 차변 합이 가장 큰 것(지급일만 쓸 때)."""
    keys = sorted({(str(r["da_date"]), r["no_acct"]) for r in rows if r.get("nm_remark") == REMARK and str(r.get("da_date", "")).startswith(f"{y}{m:02d}")})
    if not keys:
        raise Stop(f"{y}-{m:02d} 급여 전표 없음 — 먼저 회계전표처리")
    sel = lambda k: [i for i, r in enumerate(rows) if str(r.get("da_date")) == k[0] and r.get("no_acct") == k[1] and str(r.get("ty_gubn")) == "3"]
    amt = lambda k: sum(int(rows[i].get("mn_bungae1") or 0) for i in sel(k))
    if tot is None:
        k = max(keys, key=amt)
    else:
        hit = [k for k in keys if amt(k) == tot]
        if len(hit) != 1:
            raise Stop(f"{y}-{m:02d} 급여 전표 {len(keys)}개 중 차변 합이 급여대장 총합과 같은 것 {len(hit)}개 — 사람 확인(급여가 전표 뒤에 바뀐 듯)")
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


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM (급여 귀속월 = 전표 달)")
    ap.add_argument("--firm", default="도화기술", choices=list(FIRMS))
    ap.add_argument("--apply", action="store_true", help="실제 수정 (사람이 '실제 수정' 한 뒤에만)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    global FIRM, ACCT, ACCT_IN, RESEARCHERS
    FIRM = a.firm
    ACCT, ACCT_IN, RESEARCHERS = FIRMS[FIRM]
    y, m = map(int, a.month.split("-"))
    os.makedirs(OUT, exist_ok=True)
    logf = open(os.path.join(OUT, f"결과_{FIRM}_{y}{m:02d}_{datetime.datetime.now():%m%d_%H%M}.txt"), "w", encoding="utf-8")
    log = lambda s, secret="": (say(s), logf.write(s + (" " + secret if secret else "") + "\n"), logf.flush())
    log(f"{FIRM} {y}-{m:02d} 연구원 급여 분개 — {'실제 수정' if a.apply else '점검(읽기만)'}")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        sa = open_slip(c)
        last = calendar.monthrange(y, m)[1]
        rows = show_period(sa, f"{m:02d}01", f"{m:02d}{last}")
        md, idx = pay_slip(rows, y, m)
        pay = read_pay(c, y, m, int(md[2:]))
        tot = sum(x["지급액계"] for x in pay.values())
        log(f"급여대장 {len(pay)}명, 연구개발비 받는 사람 {[n for n, x in pay.items() if x.get('연구개발비')]}")
        sa.bring_to_front()
        md, idx = pay_slip(rows, y, m, tot)
        log(f"급여 전표 {m}-{md[2:]} 차변 {len(idx)}줄 {[rows[i]['cd_acctit'] for i in idx]}")
        st, who, todo, why = plan(rows, idx, pay)
        log(f"판단: {st} — {why}")
        for i, col, old, new in todo:
            log(f"  {i}번 줄 {col}: " + (f"{old} → {new}" if col != "mn_bungae1" else f"{d(old)} → {d(new)}"), secret=f"({old} → {new})" if col == "mn_bungae1" else "")
        if st != "고침" or not a.apply:
            if st == "고침":
                log("→ 고칠 것 있음. 사람이 '실제 수정' 하면 --apply")
            return
        sa.bring_to_front()
        rows = show_period(sa, md, md)   # 하루치로 다시 띄워 줄 번호 고정
        md2, idx = pay_slip(rows, y, m, tot)
        st, who, todo, why = plan(rows, idx, pay)
        if st != "고침":
            raise Stop(f"다시 띄우니 판단이 {st} — 멈춤")
        for i, col, old, new in todo:
            edit(sa, i, col, old, new)
            log(f"  고침 {i}번 줄 {col}")
        rows = show_period(sa, md, md)
        _, idx = pay_slip(rows, y, m, tot)
        st, _, _, why = plan(rows, idx, pay)
        bal = [sum(int(r.get(k) or 0) for r in rows if r.get("no_acct") == rows[idx[0]]["no_acct"]) for k in ("mn_bungae1", "mn_bungae2")]
        log(f"재조회: {st} — {why} | 전표 차대 같음 {bal[0] == bal[1]}")
        if st != "같음" or bal[0] != bal[1]:
            raise Stop("재조회가 기준과 다름 — 사람 확인")


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        say(f"멈춤 — {e}"); sys.exit(1)
