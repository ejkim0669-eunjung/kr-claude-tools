"""열린 24번 급여자료입력 탭: 구분 2.급여+상여 → 전월복사 창 문구 확인 → 예 → 지급일 20261230 Tab. 단계마다 캡처."""
import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SWSA0101" in x.url][0]
    fi = sa.locator("span.fakeinput:visible")
    assert fi.nth(0).inner_text().strip() == "2026.12" and fi.nth(1).inner_text().strip() == "1. 급여" and fi.nth(2).inner_text().strip() == ""
    sa.locator("div.fakebutton:visible", has_text="리스트 열기").first.click(); sa.wait_for_timeout(1200)
    opts = sa.locator("li:visible", has_text=re.compile(r"^\s*2\.\s*급여\+상여\s*$"))
    print("옵션 수", opts.count())
    opts.first.click(); sa.wait_for_timeout(2000)
    sa.screenshot(path=os.path.join(D, "c3_gubun.png"))
    dl = sa.locator(DLG)
    txt = [x.inner_text().strip() for x in dl.all()]
    print("창:", txt)
    if len(txt) == 1 and "전월데이터를 복사하시겠습니까" in txt[0] and "--yes" in sys.argv:
        b = dl.last.locator("button:visible")
        print("버튼:", b.all_inner_texts())
        dl.last.locator("button:visible", has_text=re.compile(r"^\s*예\s*$")).click(); sa.wait_for_timeout(2500)
        sa.screenshot(path=os.path.join(D, "c4_yes.png"))
        print("창2:", [x.inner_text().strip()[:80] for x in sa.locator(DLG).all()])
        print("fakeinput:", fi.all_inner_texts()[:4], "focus:", sa.evaluate("document.activeElement.tagName+' '+(document.activeElement.className||'')"))
