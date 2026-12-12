# 태이재 급여자료입력 귀속월·지급일 줄을 골라 조회한 채 탭을 열어 둠(읽기만). 사용: python -I open_pay.py 2026-11 5
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
y, m = map(int, sys.argv[1].split("-")); want = sys.argv[2] if len(sys.argv[2]) == 8 else f"{y}{m:02d}{int(sys.argv[2]):02d}"   # 지급일 DD 또는 YYYYMMDD
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    d, days = paydays(sa, y, m)
    if d is None: sys.exit(days)
    idx = [i for i, x in enumerate(days) if re.sub(r"\D", "", str(x.get("dt_pay")))[:8] == want]
    if len(idx) != 1: sys.exit(f"지급일 {want} 줄 {len(idx)}개")
    dpr = sa.evaluate("devicePixelRatio"); box = d.locator("canvas").first.bounding_box()
    sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (idx[0] + 0.5)) / dpr); sa.wait_for_timeout(500)
    d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
    sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(2500)
    sa.bring_to_front()
    print("열어 둠:", [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]])
