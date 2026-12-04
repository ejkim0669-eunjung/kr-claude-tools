# -*- coding: utf-8 -*-
"""위하고 SmartA 회계 — 자동전표 '수집하기' 거래처별 일괄 실행 (화면지도.md 섹션 14).
명령: "자료 수집 버튼 일괄 실행" — 실행 전에 수집 시작일·종료일(해당일)을 사람에게 묻는다.

⚠ 조회가 아니라 쓰기: '확인'을 누르면 위하고가 홈택스 등에서 자료를 받아 SmartA 에 남긴다.
준비: 9333 크롬에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭 하나.
사용:  python -I wehago_collect_axtax.py 2026-07-01 2026-12-31 --dry          명단 전체, '확인' 대신 '취소'
       python -I wehago_collect_axtax.py 2026-07-01 2026-12-31 --rows 1 --dry 명단 1번째 줄만
       python -I wehago_collect_axtax.py 2026-07-01 2026-12-31 --rows 1      실제 수집
       python -I wehago_collect_axtax.py 2026-07-01 2026-11-30 --rows 1 --check 수집 뒤 자료수집현황 완료·실패 확인 (조회만)
       python -I wehago_collect_axtax.py --selftest
수집 항목: 전자세금계산서·전자계산서·현금영수증·통장·신용카드 매입(홈택스) (사용자 지정 2026-11-30)
창 안의 홈택스 ID·PW 줄은 읽지도 누르지도 않는다. 위하고 Esc 키는 절대 쓰지 않는다.
"""
import sys, re, time, random, argparse, datetime
import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
ITEMS = [("전자세금계산서", r"^\s*전자세금계산서"), ("전자계산서", r"^\s*전자계산서"), ("현금영수증", r"^\s*현금영수증"),
         ("통장", r"^\s*통장"), ("신용카드 매입(홈택스)", r"신용카드\s*매입\s*\(\s*홈택스\s*\)")]


class Fail(Exception):
    pass


def load_targets(rows):
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if len(biz) != 10 or (rows and i not in rows):
            continue
        out.append((i, str(r[2] or "").strip(), biz))
    return out


def clamp(start, end, fs, fe):
    """수집 기간을 회계기간 [fs, fe] 안으로 줄인다. 겹치지 않으면 None."""
    s2, e2 = max(start, fs), min(end, fe)
    return (s2, e2) if s2 <= e2 else None


def is_login(pg):
    return (pg.locator("input[type=password]:visible").count() > 0
            and pg.get_by_role("button", name="로그인").locator("visible=true").count() > 0)


def set_period(sa, dl, start, end):
    """'수집 시작/종료일' dl 안의 날짜 칸만 다룬다 (ID·PW 줄은 다른 dl — 같은 fake_inputbox 모양이라 범위를 꼭 묶는다).
    칸을 누르면 연도는 이미 채워져 있어 월일 4자리만 친다. 시작일을 제목 클릭으로 확정해야 종료일 칸의 readonly 가 풀린다."""
    title = dl.locator("dt", has_text="수집 시작/종료일")
    boxes = dl.locator(".fake_inputbox")
    if boxes.count() != 2:
        raise Fail(f"기간 칸 {boxes.count()}개 (2개여야 함)")
    for k, dt in enumerate((start, end)):
        boxes.nth(k).click(); sa.wait_for_timeout(800)
        for j, ch in enumerate(dt.strftime("%m%d")):
            # ID·PW 칸에 치는 일을 막는다: 포커스가 이 기간 줄(dl — ID·PW 는 다른 줄) 안이어야 한다.
            # 첫 글자 뒤엔 날짜 칸 안쪽 숨은 입력칸으로 포커스가 옮겨 간다
            if not dl.evaluate("el => el.contains(document.activeElement) && document.activeElement.type !== 'password'"):
                raise Fail(f"입력 위치가 기간 칸이 아님 (칸 {k}, {j}번째 글자) — 치지 않고 멈춤")
            sa.keyboard.type(ch); sa.wait_for_timeout(150)
        sa.wait_for_timeout(500)
        # 새로 뜬 경고 창 글씨만 읽는다 — 수집 창(기간 줄·ID·PW 가 든 창)은 빼고
        warn = dl.evaluate("""el => [...document.querySelectorAll('.WSC_LUXDialog, .WSC_LUXAlert')]
            .filter(d => d.getClientRects().length && getComputedStyle(d).display !== 'none' && !d.contains(el)
                         && !d.querySelector('input[type=password]'))
            .map(d => d.innerText.replace(/\\s+/g, ' ').trim().slice(0, 100))""")
        if warn:
            raise Fail(f"날짜 칸 {k} 입력 뒤 경고: {warn}")
        title.click(); sa.wait_for_timeout(1200)
    shown = [re.sub(r"\D", "", t) for t in dl.locator(".fakeinput").all_inner_texts()]
    if shown != [start.strftime("%Y%m%d"), end.strftime("%Y%m%d")]:
        raise Fail(f"수집 기간이 화면에 {shown} 로 들어감 — 멈춤")


def check_status(sa, start, end):
    """자료수집현황(SAAC0110)에서 이번 수집 줄(기간이 start~end 와 똑같은 줄)의 완료·실패를 센다.
    위 표는 그림 표라 날짜 줄을 좌표로 누르고, 아래 표는 bottom_select 응답으로 읽는다 (화면지도 섹션 14).
    응답의 nm_type·cb_no·nm_bank·nm_card 에는 계좌·카드 번호가 있어 읽지 않는다."""
    link = sa.locator("a#SAAC0110.text_link").first
    if not link.is_visible():
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
    link.click(); sa.wait_for_timeout(5000)
    with sa.expect_response(lambda r: "collectingdata/top_select" in r.url, timeout=20000) as rt, \
         sa.expect_response(lambda r: "collectingdata/bottom_select" in r.url, timeout=20000) as rb:
        sa.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    dates = [x.get("da_scrpend") for x in rt.value.json().get("data") or []]
    got = {re.search(r"da_scrpend=(\d{8})", rb.value.url).group(1): rb.value.json().get("data") or []}
    # shortcut: 최근 두 날짜 줄만 본다 (수집 당일·자정 넘김). 며칠 뒤에 확인하면 날짜를 넓혀야 한다
    for i, d in enumerate(dates[:2]):
        if d in got:
            continue
        sa.wait_for_timeout(1000)
        with sa.expect_response(lambda r: "collectingdata/bottom_select" in r.url, timeout=15000) as rb:
            sa.mouse.click(64, 262 + 28 * i)  # 위 표 i번째 줄 (창 1296x758 에서 잰 좌표)
        got_d = re.search(r"da_scrpend=(\d{8})", rb.value.url).group(1)
        if got_d != d:
            raise Fail(f"자료수집현황 {d} 줄을 눌렀는데 {got_d} 가 옴 — 좌표 어긋남")
        got[d] = rb.value.json().get("data") or []
    s, e = start.strftime("%Y%m%d"), end.strftime("%Y%m%d")
    mine = [x for rows in got.values() for x in rows if x.get("da_start") == s and x.get("da_end") == e]
    if not mine:
        raise Fail(f"이번 수집 줄({s}~{e})을 못 찾음 — 본 날짜 {sorted(got)}")
    fail = [x for x in mine if x.get("error_yn") != "완료"]
    why = sorted({(x.get("nm_errview") or "")[:60] for x in fail})
    return f"확인: {len(mine)}줄 중 완료 {len(mine) - len(fail)}, 실패·기타 {len(fail)}" + (f" — 사유: {why}" if why else "")


def run_one(ctx, main, biz, start, end, dry, check=False):
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    promo = main.locator("button.mainDialog2__close:visible")
    if promo.count():
        promo.first.click(); main.wait_for_timeout(1000)
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    if btn.count() != 1:
        raise Fail(f"검색 결과 '회계' 버튼 {btn.count()}개")
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
        if promo.count():
            promo.first.click(); sa.wait_for_timeout(1000)
        # 수집 기간은 회계기간 안이어야 한다 (예: 1기가 8.11 시작이면 7월은 달력에서 못 고름) — 위쪽 기간 버튼으로 줄인다
        fy = [re.findall(r"\d{4}\.\d{2}\.\d{2}", t) for t in sa.locator("button:visible").all_inner_texts()]
        fy = [x for x in fy if len(x) == 2]
        if len(fy) != 1:
            raise Fail(f"회계기간 버튼 {len(fy)}개 — 멈춤")
        fs, fe = (datetime.datetime.strptime(x, "%Y.%m.%d").date() for x in fy[0])
        # 종료일은 오늘을 넘을 수 없다 ("수집기간 종료년월일은 현재년월일을 초과할 수 없습니다")
        c = clamp(start, end, fs, min(fe, datetime.date.today()))
        if not c:
            raise Fail(f"회계기간 {fs}~{fe} 와 지정 기간이 겹치지 않음")
        s2, e2 = c
        clip = f" (회계기간에 맞춰 {s2}~{e2})" if (s2, e2) != (start, end) else ""
        start, end = s2, e2
        if check:
            return check_status(sa, start, end) + clip
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(2000)
        go = sa.locator("button.WSC_LUXButton:visible", has_text=re.compile(r"^\s*수집하기\s*$"))
        if go.count() != 1:
            raise Fail(f"'수집하기' 버튼 {go.count()}개")
        go.click(); sa.wait_for_timeout(3000)

        dl = sa.locator("dl:visible", has=sa.locator("dt", has_text="수집 시작/종료일"))
        ul = sa.locator("ul.control_ckbox:visible")
        if dl.count() != 1 or ul.count() != 1:
            raise Fail("수집 창을 못 찾음")
        dialog = sa.locator("div:visible", has=dl).filter(has=ul).filter(
            has=sa.locator("button.SAOverConfirm", has_text="취소")).last
        missing = []
        for label, pat in ITEMS:
            b = ul.locator("li > button", has_text=re.compile(pat))
            li = b.locator("xpath=..")
            # 등록 안 된 항목은 li.disabled (흐림) — 누르면 30초 멈추므로 누르지 않는다
            if b.count() != 1 or "disabled" in (li.get_attribute("class") or "").split():
                missing.append(label); continue
            if "selected" not in (li.get_attribute("class") or ""):
                b.click(); sa.wait_for_timeout(400)
            if "selected" not in (li.get_attribute("class") or ""):
                missing.append(label)
        n_sel = ul.locator("li.selected").count()
        if n_sel != len(ITEMS) - len(missing):
            raise Fail(f"켜진 항목 {n_sel}개 — 지정하지 않은 항목이 켜져 있음, 멈춤")
        if not n_sel:
            raise Fail("켤 수 있는 항목 없음")
        set_period(sa, dl, start, end)
        note = clip + (f" (못 켠 항목: {', '.join(missing)})" if missing else "")

        if dry:
            dialog.locator("button.SAOverConfirm", has_text="취소").click(); sa.wait_for_timeout(1000)
            return f"--dry: 항목 {n_sel}개·기간 확인, 취소함{note}"
        with sa.expect_response(lambda r: "call_server_scrapping" in r.url, timeout=30000) as ri:
            dialog.locator("button.SAOverConfirm", has_text="확인").click()
        st = ri.value.status
        sa.wait_for_timeout(2500)
        alert = [t.strip().replace("\n", " ")[:100] for t in sa.locator(".WSC_LUXAlert:visible .dialog_alert").all_inner_texts()]
        if st != 200:
            raise Fail(f"수집 요청 응답 {st}{note}")
        return f"수집 요청 보냄 (항목 {n_sel}개){note}" + (f" — 안내: {alert}" if alert else "")
    finally:
        sa.close()


def selftest():
    D = datetime.date
    assert clamp(D(2026, 7, 1), D(2026, 12, 31), D(2026, 8, 11), D(2026, 12, 31)) == (D(2026, 8, 11), D(2026, 12, 31))
    assert clamp(D(2026, 7, 1), D(2026, 12, 31), D(2026, 1, 1), D(2026, 12, 31)) == (D(2026, 7, 1), D(2026, 12, 31))
    assert clamp(D(2026, 7, 1), D(2026, 12, 31), D(2025, 4, 1), D(2026, 3, 31)) is None
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("start", nargs="?", help="YYYY-MM-DD")
    ap.add_argument("end", nargs="?", help="YYYY-MM-DD")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--check", action="store_true", help="수집은 안 하고 자료수집현황에서 이번 수집 줄의 완료·실패만 센다")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not (a.start and a.end):
        raise SystemExit("수집 시작일·종료일(해당일)을 먼저 정하세요 — 예: 2026-07-01 2026-11-30")
    start, end = (datetime.date.fromisoformat(x) for x in (a.start, a.end))
    targets = load_targets(set(a.rows))
    print(f"대상 {len(targets)}곳 / 기간 {start} ~ {end}" + (" / 완료·실패 확인" if a.check else " / --dry" if a.dry else " / 실제 수집"))
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        for k, (idx, name, biz) in enumerate(targets):
            if k:
                time.sleep(random.uniform(2, 5))  # 연속 조회 사이 쉼
            try:
                msg = run_one(ctx, mains[0], biz, start, end, a.dry, a.check)
            except SystemExit:
                raise
            except Fail as e:
                msg = f"건너뜀: {e}"
            except Exception as e:
                lines = str(e).splitlines()
                msg = f"오류: {lines[0][:120]} " + next((x.strip()[:160] for x in lines if "waiting for" in x), "")
            print(f"[명단 {idx}번] {msg}", flush=True)


if __name__ == "__main__":
    main()
