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
         + 신용카드 매출(여신금융협회)은 같은 탭에서 SAAC0105 별도 창으로 이어서 (사용자 지시 2026-12-11, yeosin())
창 안의 홈택스 ID·PW 줄은 읽지도 누르지도 않는다. 위하고 Esc 키는 절대 쓰지 않는다.
"""
import os, sys, re, time, random, argparse, datetime
import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
VAT_LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 부가세신고 거래처.xlsx"  # --vat (칸 모양 같음: C 상호, D 사업자번호)
VAT_EXCLUDE = ["한미식품"]  # 사용자 지정 2026-12-08
ITEMS = [("전자세금계산서", r"^\s*전자세금계산서"), ("전자계산서", r"^\s*전자계산서"), ("현금영수증", r"^\s*현금영수증"),
         ("통장", r"^\s*통장"), ("신용카드 매입(홈택스)", r"신용카드\s*매입\s*\(\s*홈택스\s*\)")]
# 신용카드 매출(여신)은 이 창에서 못 켬 — 누르면 '신용카드메뉴의 신용카드(매출)내역수집' 으로 하라는 창 (2026-12-11 확인)


class Fail(Exception):
    pass


def load_targets(rows, vat=False):
    ws = openpyxl.load_workbook(VAT_LIST if vat else LIST, data_only=True, read_only=True).worksheets[0]
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if len(biz) != 10 or (rows and i not in rows) or (vat and any(x in str(r[2] or "").replace(" ", "") for x in VAT_EXCLUDE)):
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


def visible_alerts(sa):
    return [t.replace("\n", " ").strip()[:120] for t in sa.locator(".WSC_LUXAlert:visible, .WSC_LUXDialog:visible").all_inner_texts() if t.strip()]


def yeosin(ctx, home, start, dry):
    """신용카드 매출(여신금융협회) 수집 — 화면지도 섹션 14-여신 (2026-12-11 사용자 시연).
    자동전표 현황의 신용카드 글씨 링크 → SAAC0105 (★새 탭으로 열림, 끝나면 닫음) → '신용카드(매출) 내역 수집' 창
    → 시작일만 넣음(종료일=오늘, 잠김) → '자료수집하기' → 확인. '수집정보등록하기'(여신협회 로그인 정보로 짐작)는 누르지 않는다."""
    link = home.locator("a.data_svc_card:visible", has_text=re.compile(r"^\s*신용카드(?!\s*\()"))
    if link.count() != 1:
        raise Fail(f"신용카드 매출 링크 {link.count()}개")
    try:
        with ctx.expect_page(timeout=20000) as np:
            link.click()
    except Exception:
        raise Fail(f"신용카드 화면 새 탭이 안 열림 — 안내: {visible_alerts(home)}")
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(5000)
        if "SAAC0105" not in sa.url:
            raise Fail(f"새 탭이 신용카드 화면이 아님 — {sa.url[:70]}")
        return yeosin_collect(sa, start, dry)
    finally:
        sa.close()


def yeosin_collect(sa, start, dry):
    ok = sa.locator("button#confirm:visible")
    if ok.count():
        ok.first.click(); sa.wait_for_timeout(800)  # 들어갈 때 뜨는 안내 창
    sa.locator("button:visible", has_text=re.compile(r"신용카드\(매출\)\s*내역\s*수집")).first.click(); sa.wait_for_timeout(2000)
    dlg = sa.locator("div.dialog_data:visible", has_text="신용카드 매출자료 수집하기")
    if dlg.count() != 1:
        raise Fail(f"여신 수집 창 {dlg.count()}개")
    if dlg.locator("input[type=password]").count():
        raise Fail("수집 창에 비밀번호 칸 — 손대지 않고 멈춤")
    boxes = dlg.locator(".fake_inputbox")
    if boxes.count() != 2:
        raise Fail(f"기간 칸 {boxes.count()}개 (2개여야 함)")
    today = datetime.date.today()
    s = max(start, today - datetime.timedelta(days=180))  # 유의사항: 시작~종료 6개월 넘지 않음
    title = dlg.get_by_text(re.compile(r"수집\s*시작\s*/\s*종료일\s*설정")).first
    want = [s.strftime("%Y%m%d"), today.strftime("%Y%m%d")]
    boxes.nth(0).click(); sa.wait_for_timeout(800)
    for j, ch in enumerate(want[0]):  # 이 창은 연도도 비어 있어 8자리 (수집하기 창은 4자리)
        if not dlg.evaluate("el => el.contains(document.activeElement) && document.activeElement.type !== 'password'"):
            raise Fail(f"입력 위치가 여신 시작일 칸이 아님 ({j}번째 글자) — 치지 않고 멈춤")
        sa.keyboard.type(ch); sa.wait_for_timeout(150)
    title.click(); sa.wait_for_timeout(1000)
    shown = [re.sub(r"\D", "", t) for t in dlg.locator(".fakeinput").all_inner_texts()]
    # 종료일 칸은 늘 잠김(datedisabled). 여신 수집을 한 번도 안 한 곳은 연도만 보인다(2026-12-11 dry 22곳) — 칠 수 없으니 그대로 둔다
    blank_end = shown[:1] == want[:1] and shown[1:] == [today.strftime("%Y")]
    if shown != want and not blank_end:
        end_cls = dlg.locator(".fake_inputbox").nth(1).evaluate("e => e.parentElement.className + ' / ' + e.className")
        raise Fail(f"여신 기간이 화면에 {shown} 로 들어감 — 멈춤 (종료칸 {end_cls}, 안내 {visible_alerts(sa)})")
    if dry:
        dlg.locator("button.SAOverConfirm", has_text="닫기").click(); sa.wait_for_timeout(800)
        return f"--dry 기간 {s}~" + ("(종료일 빈 칸·잠김 — 첫 수집)" if blank_end else f"{today}") + " 확인, 닫음"
    dlg.locator("button.SAOverConfirm", has_text="자료수집하기").click(); sa.wait_for_timeout(1500)
    ok = sa.locator("button#confirm:visible")
    if ok.count() != 1:
        raise Fail(f"수집 확인 창 못 찾음 — 안내: {visible_alerts(sa)}")
    ok.click(); sa.wait_for_timeout(3000)
    busy = sa.get_by_text("신용카드 내역을 수집하고 있습니다")
    for _ in range(150):  # 최대 5분
        if not busy.count() or not busy.first.is_visible():
            break
        sa.wait_for_timeout(2000)
    else:
        raise Fail("수집 5분 넘음 — 결과 미확인")
    sa.wait_for_timeout(1500)
    alert = visible_alerts(sa)  # 끝난 뒤 문구는 시연 기록에 없어 그대로 보여 준다
    return f"수집 {s}~{today}" + (f" — 안내: {alert}" if alert else "")


def run_one(ctx, main, biz, start, end, dry, check=False, name=None, row=None, yeosin_only=False):
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    promo = main.locator("button.mainDialog2__close:visible")
    if promo.count():
        promo.first.click(); main.wait_for_timeout(1000)
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    if btn.count() != 1:
        if not name:
            raise Fail(f"검색 결과 '회계' 버튼 {btn.count()}개")
        # 같은 사업자번호 회사 여럿 → 자동전표 전송과 같은 규칙(상호·'김은정' 꼬리표·PICK_MARK)으로 하나만 (2026-12-08)
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import wehago_autoslip_send_axtax as A
        try:
            btn = A.pick_quick(main, biz, name, row)
        except A.Fail as e:
            raise Fail(str(e))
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
        # 위하고 공지 창(예: '일부 서비스 이용 제한 안내', 2026-12-08)이 메뉴를 가린다 — '닫기'만, '다시 보지 않기'는 안 누름
        notice = sa.locator(".WSC_LUXDialog:visible button.close_btn", has_text="닫기")
        if notice.count():
            notice.first.click(); sa.wait_for_timeout(1000)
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
        if yeosin_only:
            return "여신: " + yeosin(ctx, sa, start, dry) + clip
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
            if b.count() != 1:
                missing.append(f"{label}(버튼 {b.count()}개)"); continue
            if "disabled" in (li.get_attribute("class") or "").split():
                missing.append(f"{label}(비활성)"); continue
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
            msg = f"--dry: 항목 {n_sel}개·기간 확인, 취소함{note}"
        else:
            with sa.expect_response(lambda r: "call_server_scrapping" in r.url, timeout=30000) as ri:
                dialog.locator("button.SAOverConfirm", has_text="확인").click()
            st = ri.value.status
            sa.wait_for_timeout(2500)
            alert = [t.strip().replace("\n", " ")[:100] for t in sa.locator(".WSC_LUXAlert:visible .dialog_alert").all_inner_texts()]
            if st != 200:
                raise Fail(f"수집 요청 응답 {st}{note}")
            msg = f"수집 요청 보냄 (항목 {n_sel}개){note}" + (f" — 안내: {alert}" if alert else "")
        try:
            return msg + " / 여신: " + yeosin(ctx, sa, start, dry)
        except Fail as e:
            return msg + f" / 여신 건너뜀: {e}"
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
    ap.add_argument("--vat", action="store_true", help="명단 = 김은정 부가세신고 거래처.xlsx (한미식품 제외)")
    ap.add_argument("--yeosin-only", action="store_true", help="수집하기 창(5항목)은 건너뛰고 신용카드 매출(여신)만")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not (a.start and a.end):
        raise SystemExit("수집 시작일·종료일(해당일)을 먼저 정하세요 — 예: 2026-07-01 2026-11-30")
    start, end = (datetime.date.fromisoformat(x) for x in (a.start, a.end))
    targets = load_targets(set(a.rows), a.vat)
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
                msg = run_one(ctx, mains[0], biz, start, end, a.dry, a.check, name, idx if a.vat else None, a.yeosin_only)  # PICK_MARK 번호는 부가세신고 명단 기준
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
