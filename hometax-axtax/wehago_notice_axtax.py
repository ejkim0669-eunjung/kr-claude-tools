# -*- coding: utf-8 -*-
"""위하고 SmartA — 4대보험 예수금 월별고지내역 관리(SWSM0301) 공단EDI 수집 후 개인별 고지내역 화면 캡처.

준비: 9333 크롬(chrome-profile)에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭이 열려 있을 것.
사용:  python -I wehago_notice_axtax.py 2026-11              명단 전체 (건강보험 칸 X 는 제외)
       python -I wehago_notice_axtax.py 2026-11 --rows 1 3   명단 1·3번째 줄만
       python -I wehago_notice_axtax.py 2026-11 --dry        수집 창까지만 열고 '취소' (아무것도 남기지 않음)
저장:  바탕 화면\\4대보험 고지\\{명단 상호}\\건강보험 개인별고지내역_{상호}_{YYYY-MM}.png
순서는 2026-11-30 사용자가 직접 한 것을 기록해 그대로 옮겼다 (화면지도.md 섹션 9).
"""
import sys, os, re, time, argparse, datetime
import openpyxl
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "사회보험 조회명단.xlsx")  # 다음 작업 명단은 이 파일을 바꿔 끼운다
SAVE_BASE = r"C:\Users\admin\Desktop\4대보험 고지"
COL_HEALTH = 4  # 명단 '건강보험' 칸 (0부터). 표시가 있으면 제외 — X 뜻은 사용자 확인("명단대로")


def load_targets(rows):
    ws = openpyxl.load_workbook(LIST, data_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        if not r[1] or (rows and i not in rows) or (not rows and r[COL_HEALTH] is not None):
            continue
        out.append((i, str(r[1]).strip(), re.sub(r"\D", "", str(r[2] or ""))))
    return out


def is_login(pg):
    return pg.locator("input[type=password]").count() > 0


def run_one(c, main, idx, name, biz, y, m, dry):
    tag = f"[명단 {idx}번]"
    if len(biz) != 10:
        return f"{tag} 사업자번호 없음 — 건너뜀"
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")

    # 1) 메인에서 사업자번호 검색 → 보이는 '급여' 버튼이 정확히 하나여야 한다
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="급여")
    if btn.count() != 1:
        return f"{tag} 검색 결과 '급여' 버튼 {btn.count()}개 — 건너뜀"

    # 2) SmartA 새 탭 → 사회보험신고관리 → 4대보험 예수금 월별고지내역 관리
    with c.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        close = sa.locator("button[class*=commonDialog][class*=__close]:visible")  # 홍보 창
        if close.count():
            close.first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#menu_6").click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSM0301.text_link").click(); sa.wait_for_timeout(6000)

        # 3) 사업장 코드도움 → 첫 줄 확인. 목록이 canvas 라 못 읽으므로, 고른 뒤 사업장관리번호로 검증
        sa.locator("div.LS_ngh_input2", has_text="사업장코드").locator("button.WSC_LUXButton").first.click()
        sa.wait_for_timeout(2500)
        sa.get_by_role("button", name="확인(enter)").click(); sa.wait_for_timeout(2000)
        sa.wait_for_timeout(2000)
        mgmt = sa.evaluate(r"""() => [...document.querySelectorAll('input,div,span')]
            .map(e => (e.value !== undefined && e.tagName === 'INPUT' ? e.value : (e.children.length ? '' : e.textContent)).trim())
            .find(v => /^\d{3}-\d{2}-\d{5}-\d$/.test(v)) || ''""")
        if re.sub(r"\D", "", mgmt)[:10] != biz:
            return f"{tag} 고른 사업장의 관리번호가 사업자번호와 다름 — 건너뜀 (사업장이 여럿일 수 있음)"

        # 4) 조회년월: 달력에서 m월 (연도는 화면 기본값 사용 — 아래에서 검증)
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        mb = sa.locator("td.date_day button:visible", has_text=re.compile(rf"^{m}월$"))
        if mb.count() != 1:
            return f"{tag} 달력 {m}월 버튼 {mb.count()}개 — 건너뜀"
        mb.click(); sa.wait_for_timeout(2500)
        ym_ok = sa.evaluate(f"""() => [...document.querySelectorAll('input, .fake_inputbox')]
            .some(e => (e.tagName === 'INPUT' ? e.value : e.textContent).replace(/\\D/g, '').startsWith('{y}{m:02d}'))""")
        if not ym_ok:
            return f"{tag} 조회년월이 {y}.{m:02d} 로 안 바뀜 — 건너뜀"

        # 5) '자료 수집 요청 가능한 시간' 이 남아 있어도 5초만 기다리고 진행 (사용자 지정 2026-11-30)
        if sa.get_by_text("자료 수집 요청 가능한 시간").count():
            sa.wait_for_timeout(5000)

        # 아직 수집 안 한 달은 "조회할 데이터가 존재하지 않습니다" 창이 수집 버튼을 가림 → 확인 (2026-12-21)
        if sa.get_by_text("조회할 데이터가 존재하지 않습니다").count():
            sa.locator("button:visible", has_text=re.compile("^확인$")).last.click(); sa.wait_for_timeout(1000)

        # 6) 공단EDI 수집하기: 국민연금 EDI 체크 + '급여자료가 입력 된 전체사원' (기본값은 국민연금 미체크·실패사원)
        sa.get_by_role("button", name="공단EDI 수집하기").click(); sa.wait_for_timeout(2500)
        nps = sa.locator("label:visible", has_text="국민연금 EDI")
        if not nps.locator("input").is_checked():
            nps.click(); sa.wait_for_timeout(500)
        sa.locator("label:visible", has_text="급여자료가 입력 된 전체사원").click(); sa.wait_for_timeout(500)
        if dry:
            sa.get_by_role("button", name="취소", exact=True).click()
            return f"{tag} --dry: 수집 창까지 확인, 취소함"
        sa.get_by_role("button", name="수집하기", exact=True).click(); sa.wait_for_timeout(1500)
        sa.locator("#confirm:visible").first.click()  # "[YYYY년 M월] 보험료 고지내역 자료를 수집중입니다"

        # 7) 조회 1회 → 자료(사원 줄)가 안 보이면 최대 3번 더 → 5초 → 캡처 (사용자 지정)
        no_data = lambda: sa.get_by_text(re.compile(r"총 인원\s*:\s*0명")).count() > 0
        for _ in range(4):
            sa.wait_for_timeout(2000)
            sa.get_by_role("button", name="조회", exact=True).click()
            sa.wait_for_timeout(2000)
            if not no_data():
                break
        sa.wait_for_timeout(5000)
        today = datetime.date.today().isoformat()
        fresh = sa.get_by_text(re.compile(rf"최종 수집 일시\s*:\s*{today}")).count() > 0
        d = os.path.join(SAVE_BASE, name)
        os.makedirs(d, exist_ok=True)
        path = os.path.join(d, f"건강보험 개인별고지내역_{name}_{y}-{m:02d}.png")
        sa.screenshot(path=path)
        return (f"{tag} 캡처 저장 {os.path.getsize(path):,}바이트"
                + (" — 조회 4번에도 자료 없음(총 인원 0명), 확인 필요" if no_data() else "")
                + ("" if fresh else " — 최종 수집 일시가 오늘이 아님, 확인 필요"))
    finally:
        sa.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym", help="YYYY-MM")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--dry", action="store_true")
    a = ap.parse_args()
    y, m = map(int, a.ym.split("-"))
    targets = load_targets(set(a.rows))
    print(f"대상 {len(targets)}곳 / {y}년 {m}월" + (" / --dry" if a.dry else ""))
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main = mains[0]
        main.bring_to_front()
        for idx, name, biz in targets:
            try:
                print(run_one(c, main, idx, name, biz, y, m, a.dry), flush=True)
            except SystemExit:
                raise
            except Exception as e:
                print(f"[명단 {idx}번] 오류: {str(e).splitlines()[0][:120]}", flush=True)
            time.sleep(3)  # 연속 조회 사이 쉼


if __name__ == "__main__":
    main()
