# 태이재 SmartA 화면 하나 열고 응답 json·사진 저장 (읽기만, 2026-12-10). 사용: python -I swbu_probe.py SWBU0102 [menu_8]
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
from dohwa_payroll_check_axtax import nav
HERE = os.path.dirname(os.path.abspath(__file__))
mid, menu = sys.argv[1], (sys.argv[2] if len(sys.argv) > 2 else "menu_8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    for pg in c.pages:   # 앞 조사에서 남긴 humanresource 탭 닫기
        if "smarta.wehago.com" in pg.url and "humanresource" in pg.url: pg.close()
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    got = []
    sa.on("response", lambda r: got.append(r) if mid.lower() in r.url.lower() else None)
    try:
        dc.MARK.setdefault(mid, '사업소득'); nav(sa, mid); sa.wait_for_timeout(3000)
        sa.screenshot(path=os.path.join(HERE, f"{mid}_처음.png"))
        print("조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:8])
        print("창:", [t[:200].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
        for i, r in enumerate(got):
            try: j = r.json()
            except Exception: continue
            fn = os.path.join(HERE, f"{mid}_resp{i}.json"); json.dump(j, open(fn, "w", encoding="utf-8"), ensure_ascii=False)
            print(r.url.split("?")[0][-60:], "→", os.path.basename(fn), len(json.dumps(j)))
    finally:
        sa.close()
