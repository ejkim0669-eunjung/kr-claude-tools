# -*- coding: utf-8 -*-
"""고정자산등록(SAAS0101) — 전표에 자산 계정으로 들어간 올해 줄을 '전표불러오기'로 등록 (2026-12-19 아이러브안과 4건 실제 등록·재조회 확인).

  python -I wehago_fa_register_axtax.py --firm 아이러브안과            미리보기: 불러오기 목록(번호·계정·자산명·금액 자릿수·등록여부) + 올해 등록된 자산 상세
  python -I wehago_fa_register_axtax.py --firm 아이러브안과 --apply 3,4,5,6 [--years 5] [--biz 48]
        ★등록할 줄 번호는 사람이 미리보기 보고 정함(취소·재발행 묶음은 남는 줄만). 적용 뒤 등록하고 다시 조회해 상세 대조.

화면 순서(화면지도 섹션 58): 회사 SmartA 탭 메뉴 검색 '고정자산등록' → 새 탭 → 오른쪽 위 기능(button#collect) > 전표데이터 불러오기
  → 창 목록(GET saas0101/dig/slipcall/) 줄 체크(checkRows) → 일괄등록 업종코드 칸 48 Enter → '업종코드도움' 창에서 cd_biztyp 줄 setCurrent → 선택
  → 적용(경비구분·업종만 채움, '등록하시겠습니까?' 확인) → ★내용연수는 일괄 칸이 안 먹어 줄마다 nm_year 칸 showEditor → 5 Enter('5년')
  → 고정자산등록 반영 → '등록하시겠습니까?' 확인 → POST saas0101/dig/slipcall/ → 목록 재조회.
취득가 = 전표 분개 금액(불공이면 부가세 포함). 상각법은 목록 기본(정률법) 그대로. Esc 금지. 로그인은 사람.
"""
import argparse, json, re, sys
from playwright.sync_api import sync_playwright
sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, is_login, Laps

ap = argparse.ArgumentParser()
ap.add_argument("--firm", required=True)
ap.add_argument("--apply", help="등록할 불러오기 줄 번호(1부터) 쉼표")
ap.add_argument("--years", default="5")
ap.add_argument("--biz", default="48", help="업종코드(48 = 보건업 및 사회복지 서비스업)")
a = ap.parse_args()
G = "Grids.getActiveGrid()"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
digits = lambda v: f"{'-' if v < 0 else ''}{len(str(abs(int(v))))}자리"


def stop(msg):
    raise SystemExit(f"[멈춤] {msg}")


def fa_tab(c):
    for x in c.pages:
        if "SAAS0101" in x.url and a.firm in x.locator("body").inner_text()[:3000]:
            return x
    tabs = [x for x in c.pages if "smarta.wehago.com" in x.url and a.firm in x.locator("body").inner_text()[:3000]]
    if not tabs:
        if a.firm == "아이러브안과":
            sys.path.insert(0, __file__.rsplit("\\", 1)[0])
            from ilove_slip_axtax import open_screen
            tabs = [open_screen(c)[0]]
        else:
            stop(f"{a.firm} SmartA 회계 탭을 먼저 열어 두세요")
    sa = tabs[0]
    if is_login(sa):
        stop("로그인 화면 — 사람이 로그인")
    box = sa.get_by_placeholder(re.compile("메뉴명을 입력"))
    box.click(); box.fill("고정자산등록"); sa.wait_for_timeout(1500)
    sug = sa.locator("a:visible,li:visible", has_text=re.compile(r"^\s*고정자산등록\s*$"))
    if not sug.count():
        stop("메뉴 검색에 '고정자산등록' 없음")
    with c.expect_page(timeout=20000) as np:
        sug.first.click()
    nw = np.value; nw.wait_for_load_state("domcontentloaded")
    for _ in range(15):
        nw.wait_for_timeout(1000)
        if "SAAS0101" in nw.url and "고정자산등록" in nw.locator("body").inner_text()[:800]:
            break
    else:
        stop("고정자산등록 새 탭이 안 뜸")
    for b in nw.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    return nw


def list_assets(nw):
    with nw.expect_response(lambda r: r.url.split("?")[0].endswith("/smarta/saas0101/") and r.request.method == "GET", timeout=30000) as rr:
        nw.locator("button:visible", has_text="조회").last.click()
    j = rr.value.json()
    nw.wait_for_timeout(1500)
    return j["resultData"] if isinstance(j, dict) else j


def detail(nw, rows, key):
    """목록에서 그 자산 줄을 골라(선택만) 상세 GET 응답."""
    nw.mouse.click(200, 280); nw.wait_for_timeout(800)
    i = next(k for k, r in enumerate(rows) if r["key_fixast"] == key)
    with nw.expect_response(lambda r: r.url.split("?")[0].endswith("/smarta/saas0101/") and r.request.method == "GET", timeout=20000) as rr:
        nw.evaluate(f"() => {{ const g = {G}; g.setTopItem(Math.max(0, {i} - 2)); g.setCurrent({{itemIndex: {i}, column: 'nm_fixast'}}) }}")
    d = rr.value.json()
    return (d["resultData"] if isinstance(d, dict) else d)[0]


def open_slipcall(nw):
    nw.locator("button#collect").click(); nw.wait_for_timeout(1000)
    with nw.expect_response(lambda r: "slipcall" in r.url and r.request.method == "GET", timeout=20000) as rr:
        nw.get_by_text("전표데이터 불러오기", exact=True).filter(visible=True).first.click()
    nw.wait_for_timeout(1500)
    return rr.value.json()


def confirm_register(nw):
    q = nw.get_by_text("등록하시겠습니까?").filter(visible=True)
    for _ in range(10):
        if q.count():
            break
        nw.wait_for_timeout(300)
    if q.count() != 1:
        stop("'등록하시겠습니까?' 창이 안 뜸 — 화면 확인")
    nw.get_by_role("button", name="확인", exact=True).filter(visible=True).last.click(); nw.wait_for_timeout(2000)


t = Laps()
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    nw = fa_tab(c); nw.bring_to_front()
    slips = open_slipcall(nw)
    print(f"[전표불러오기] {len(slips)}줄 (yn 1=등록됨 2=안 됨)")
    for n, r in enumerate(slips, 1):
        print(f"  {n}. {r['da_date']} {r['acttax_no']} {r['nm_acc']} | {r['nm_jasan']} | {digits(r['money'])} | yn {r['yn']}")
    dlg = nw.locator(DLG).filter(has_text="전표불러오기")
    t.lap("불러오기 조회")
    if a.apply:
        pick = [int(x) - 1 for x in a.apply.split(",")]
        if any(not 0 <= i < len(slips) for i in pick) or any(slips[i]["money"] <= 0 or slips[i]["yn"] != 2 for i in pick):
            stop("고른 줄 번호가 없거나 음수·이미 등록된 줄")
        nw.mouse.click(820, 456); nw.wait_for_timeout(800)             # 창 그리드 활성(선택만)
        nw.evaluate(f"() => {G}.checkRows({pick}, true)")
        if nw.evaluate(f"() => {G}.getCheckedRows()") != pick:
            stop("체크 줄이 고른 줄과 다름")
        biz = [e for e in nw.locator("input:visible").all() if e.evaluate("e => { const r = e.getBoundingClientRect(); return r.top > 270 && r.top < 300 && r.left > 780 && r.left < 850 }")]
        if len(biz) != 1:
            stop(f"일괄등록 업종코드 칸 {len(biz)}개")
        biz[0].click(); nw.keyboard.type(a.biz, delay=80); nw.keyboard.press("Enter"); nw.wait_for_timeout(1500)
        helps = nw.locator(DLG).filter(has_text="업종코드도움")
        if helps.count():
            k = nw.evaluate(f"() => {{ const d = {G}.getDataProvider(); for (let i = 0; i < d.getRowCount(); i++) if (d.getValue(i, 'cd_biztyp') === {json.dumps(a.biz)}) return i; return -1 }}")
            if k < 0:
                stop(f"업종코드 {a.biz} 없음")
            nw.evaluate(f"() => {{ const g = {G}; g.setTopItem(Math.max(0, {k} - 2)); g.setCurrent({{itemIndex: {k}}}) }}"); nw.wait_for_timeout(500)
            helps.get_by_role("button", name="선택", exact=True).click(); nw.wait_for_timeout(1200)
        nw.mouse.click(1000, 456); nw.wait_for_timeout(600)
        nw.evaluate(f"() => {G}.cancel()")
        if nw.evaluate(f"() => {G}.getCheckedRows()") != pick:
            stop("업종 고른 뒤 체크가 바뀜")
        dlg.get_by_role("button", name="적용", exact=True).click(); nw.wait_for_timeout(1200)
        confirm_register(nw)
        for i in pick:                                                 # 일괄 내용연수 칸은 안 먹음 → 줄마다
            nw.evaluate(f"() => {{ {G}.setFocus(); {G}.setCurrent({{dataRow: {i}, column: 'nm_year'}}) }}"); nw.wait_for_timeout(400)
            nw.evaluate(f"() => {G}.showEditor()"); nw.wait_for_timeout(400)
            nw.keyboard.type(a.years, delay=80); nw.keyboard.press("Enter"); nw.wait_for_timeout(1000)
        got = nw.evaluate(f"() => {G}.getDataProvider().getJsonRows(0, -1)")
        bad = [i + 1 for i in pick if got[i]["nm_year"] != f"{a.years}년" or got[i]["cd_cost"] != a.biz]
        if bad:
            stop(f"줄 {bad} 내용연수·업종이 안 들어감 — 반영 안 함")
        with nw.expect_response(lambda r: "slipcall" in r.url and r.request.method == "POST", timeout=30000) as rr:
            dlg.get_by_role("button", name="고정자산등록 반영", exact=True).click(); nw.wait_for_timeout(1500)
            confirm_register(nw)
        print("[반영] 응답", rr.value.status)
        t.lap("등록")
    dlg.get_by_role("button", name="취소", exact=True).click(); nw.wait_for_timeout(1500)
    rows = list_assets(nw)
    year = str(max(int(str(r["da_acquire"])[:4]) for r in rows if r.get("da_acquire")))
    new = [r for r in rows if str(r.get("da_acquire", "")).startswith(year)]
    print(f"[등록된 {year}년 취득 자산] {len(new)}건 (목록 {len(rows)}줄)")
    for r in new:
        d = detail(nw, rows, r["key_fixast"])
        print(f"  {d['cd_acctit']} {d['cd_fixast']} {d['nm_fixast'][:30]} | 취득 {d['da_acquire']} | 신규취득 {digits(d['mn_new'])} | "
              f"{d['ty_deprecal_v']} {d['ty_conts']:g}년 률 {d['rt_depre']} | 업종 {d['cd_biztyp']} | {d['ty_cost_v']} | 회사계상상각비 {digits(d['mn_codepre'])}")
        src = [s for s in slips if s["nm_jasan"].strip() == d["nm_fixast"].strip() and str(s["da_date"]) == str(d["da_acquire"]) and s["money"] > 0]
        mon = 13 - int(str(d["da_acquire"])[4:6])                     # 취득월부터 12월까지
        want = int(d["mn_new"] * d["rt_depre"] * mon / 12)
        print(f"     전표 금액과 {'같음' if len(src) == 1 and src[0]['money'] == d['mn_new'] else '★다름/못 찾음'} · "
              f"상각비 {'같음' if abs(want - d['mn_codepre']) <= 1 else '★다름'}(취득가×률×{mon}/12)")
    if a.apply:
        regd = {(r["nm_jasan"].strip(), str(r["da_date"])) for i, r in enumerate(slips) if i in [int(x) - 1 for x in a.apply.split(",")]}
        have = {(r["nm_fixast"].strip(), str(r["da_acquire"])) for r in new}
        print("[재검사]", "고른 줄 모두 등록됨" if regd <= have else f"★빠진 줄 {regd - have}")
    t.lap("재조회")
    print(t)
