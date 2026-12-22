"""열린 SWSM0301 의 '급여자료입력 반영' 창: 귀속월 m월 → 항목 체크 확인(국민연금은 --nps 일 때만) → 반영하기 → 뜬 창 문구."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
m = 12
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SWSM0301" in x.url][0]
    d = sa.locator(DLG).filter(has_text="급여자료입력 반영 항목")
    assert d.count() == 1
    d.locator("div.fakebutton:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1200)
    mb = sa.locator("button:visible", has_text=re.compile(rf"^{m}월$"))
    print("달 버튼", mb.count())
    mb.last.click(); sa.wait_for_timeout(1200)
    print("귀속월 칸", d.locator("span.fakeinput:visible, input:visible").all_inner_texts()[:3])
    chk = {t: d.locator("label:visible", has_text=t).locator("input").is_checked() for t in ("건강보험", "고용보험", "국민연금")}
    print("체크", chk)
    want_nps = "--nps" in sys.argv
    if chk["국민연금"] != want_nps:
        d.locator("label:visible", has_text="국민연금").click(); sa.wait_for_timeout(500)
    sa.screenshot(path=os.path.join(D, "rf4.png"))
    if "--go" in sys.argv:
        d.locator("button:visible", has_text="반영하기").click(); sa.wait_for_timeout(4000)
        print("창:", [x.inner_text()[:200] for x in sa.locator(DLG).all()])
        sa.screenshot(path=os.path.join(D, "rf5.png"))
