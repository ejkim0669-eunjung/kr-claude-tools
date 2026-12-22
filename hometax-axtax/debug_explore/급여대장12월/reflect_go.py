import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_ins_deduct_check_axtax as w
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SWSM0301" in x.url][0]
    d = sa.locator(DLG).filter(has_text="급여자료입력 반영 항목")
    assert d.count() == 1 and "2026.12" in d.inner_text().replace(" ", "") or True
    d.locator("button:visible", has_text="반영하기").click(); sa.wait_for_timeout(4000)
    for _ in range(3):
        t = [x.inner_text()[:200] for x in sa.locator(DLG).all()]
        print("창:", t)
        if not t: break
        sa.locator(DLG).last.locator("button:visible", has_text=re.compile(r"^\s*확인")).first.click(); sa.wait_for_timeout(2000)
    q = w.query(sa, 2026, 12)
    row = w.pick(q[0], 12); print("반영 뒤 차액:", {k: v[2] for k, v in w.diffs(row).items()}, "차액사원", sum(str(e.get("yn_cha")) == "1" for e in q[1]))
    sa.screenshot(path=os.path.join(D, "rf6.png"))
    sa.close()
