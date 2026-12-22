import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_ins_deduct_check_axtax as w
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SWSM0301" in x.url][0]
    d = sa.locator(DLG).filter(has_text="급여자료입력의 공제 금액으로 반영합니다")
    assert d.count() == 1
    d.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).click(); sa.wait_for_timeout(4000)
    print("창:", [x.inner_text()[:200] for x in sa.locator(DLG).all()])
    sa.screenshot(path=os.path.join(D, "rf3.png"))
    for b in sa.locator(DLG).locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).all(): b.click(); sa.wait_for_timeout(1000)
    q = w.query(sa, 2026, 12)
    row = w.pick(q[0], 12); print("반영 뒤:", {k: v[2] for k, v in w.diffs(row).items()}, "차액사원", sum(str(e.get("yn_cha")) == "1" for e in q[1]))
    sa.close()
