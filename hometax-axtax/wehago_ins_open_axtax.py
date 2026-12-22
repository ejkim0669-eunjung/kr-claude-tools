"""위하고 — 사회보험 조회명단의 한 회사를 SmartA 4대보험 예수금 월별고지내역 관리(SWSM0301)까지 열어 두기만 함(읽기·쓰기 없음).
python -I wehago_ins_open_axtax.py [명단번호]   (없으면 첫 대상, 'next' 면 지난번 다음 대상)
대상 = wehago_notice 와 같은 규칙(건강보험 칸 빈 줄) — 플레이모도 제외. 앞서 연 SmartA 탭은 닫고 새로 엶.
"""
import os, sys
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # -I 는 스크립트 폴더를 안 넣음
from axtax_common import CDP, WORK, SEARCH_PH, wehago_main, is_login
from wehago_notice_axtax import load_targets

sys.stdout.reconfigure(encoding="utf-8")
LAST = os.path.join(WORK, "wehago_ins_open_last.txt")  # 지난번 연 명단 번호(숫자만)


def pick(targets, arg):
    if arg == "next":
        last = int(open(LAST).read()) if os.path.exists(LAST) else 0
        return next((t for t in targets if t[0] > last), None)
    if arg:
        return next((t for t in targets if t[0] == int(arg)), None)
    return targets[0] if targets else None


def main():
    targets = [t for t in load_targets(None) if "플레이모도" not in t[1]]
    t = pick(targets, sys.argv[1] if len(sys.argv) > 1 else "")
    if not t:
        raise SystemExit(f"열 대상 없음 (대상 {len(targets)}곳)")
    idx, name, biz = t
    pos = targets.index(t) + 1
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_pg = wehago_main(ctx)
        for pg in ctx.pages:
            if "smarta.wehago.com" in pg.url:
                pg.close()
        box = main_pg.get_by_placeholder(SEARCH_PH)
        box.fill(biz); box.press("Enter"); main_pg.wait_for_timeout(3000)
        btn = main_pg.locator("button.btn_quick:visible", has_text="급여")
        if btn.count() != 1:
            raise SystemExit(f"[명단 {idx}번] '급여' 버튼 {btn.count()}개 — 못 엶")
        with ctx.expect_page(timeout=20000) as np:
            btn.click()
        sa = np.value
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단 (사람이 로그인)")
        close = sa.locator("button[class*=commonDialog][class*=__close]:visible")  # 홍보 창
        if close.count():
            close.first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#menu_6").click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSM0301.text_link").click(); sa.wait_for_timeout(4000)
        sa.bring_to_front()
        open(LAST, "w").write(str(idx))
        print(f"[명단 {idx}번] 열림 — 대상 {pos}/{len(targets)}째. 다음: python -I wehago_ins_open_axtax.py next")


if __name__ == "__main__":
    main()
