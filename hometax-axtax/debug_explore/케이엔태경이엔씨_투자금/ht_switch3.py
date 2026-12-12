# 수임사업자 전환(조회용): 상호로 조회 → 케이엔태경 줄이 정확히 하나면 선택·확인 — 2026-12-10
import sys, os
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
W = "#mf_txppWframe_UTEETZZA21_wframe"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = [x for x in c.pages if "hometax.go.kr" in x.url][-1]
    pg.fill(f"{W}_input18", "케이엔태경"); pg.wait_for_timeout(500)
    btn = pg.locator(f"[id^='{W[1:]}']:visible", has_text="조회").locator("visible=true")
    btn = pg.locator(f"{W} input[type=button][value='조회']:visible, {W} a:visible:text-is('조회'), {W} button:visible:text-is('조회')")
    print("조회 버튼", btn.count()); btn.first.click(); pg.wait_for_timeout(3500)
    rows = pg.locator(f"{W} tr:visible", has_text="케이엔태경")
    print("줄", rows.count(), [rows.nth(i).inner_text().replace('\n', ' ')[:40] for i in range(rows.count())])
    if rows.count() == 1:
        rows.first.locator("input[type=radio]").evaluate("e=>e.click()"); pg.wait_for_timeout(800)
        ok = pg.locator(f"{W} input[type=button][value='확인']:visible, {W} a:visible:text-is('확인'), {W} button:visible:text-is('확인')")
        print("확인 버튼", ok.count()); ok.first.click(); pg.wait_for_timeout(4000)
    pg.screenshot(path=os.path.join(HERE, "홈택스_전환뒤.png"))
