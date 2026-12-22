"""태그등록 창(열린 상태): 칩은 '수임처정보'~'회사등록' 사이 글자. X = 칩 글자 오른쪽 10px. 등록까지."""
import re, sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from wehago_new_client_axtax import search_count
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    top = m.locator("text=수임처정보 >> visible=true").first.bounding_box()["y"]
    bot = m.locator("text=회사등록 >> visible=true").first.bounding_box()["y"]
    def chips():
        loc = m.locator(".WSC_LUXTag span >> visible=true")
        out = []
        for i in range(loc.count()):
            b = loc.nth(i).bounding_box()
            if b and top + 15 < b["y"] < bot - 30 and loc.nth(i).evaluate("e=>{const b=e.getBoundingClientRect();const t=document.elementFromPoint(b.x+b.width/2,b.y+b.height/2);return t===e||e.contains(t)}"):  # 창에 가려진 뒤 글자 제외
                t = loc.nth(i).inner_text().strip()
                if t not in ("태그는",): out.append((t, b))
        return out
    c = chips(); print("칩:", [t for t, _ in c])
    assert [t for t, _ in c] == ["김은정법인"], c
    m.locator(".WSC_LUXTag:has-text('김은정법인') button >> visible=true").first.click(); time.sleep(0.6)
    print("지운 뒤:", [t for t, _ in chips()])
    assert not chips()
    lab = m.locator("text=수임처정보 >> visible=true").first.bounding_box()
    m.mouse.click(lab["x"] + 200, lab["y"] + lab["height"] + 40); time.sleep(0.4)
    m.keyboard.type("김은정법인사업자", delay=60); m.keyboard.press("Enter"); time.sleep(0.8)
    now = [t for t, _ in chips()]; print("넣은 뒤:", now); assert now == ["김은정법인사업자"], now
    btn = m.locator("button:has-text('등록') >> visible=true").filter(has_text=re.compile("^등록$"))
    assert btn.count() == 1; btn.first.click(); time.sleep(2)
    print("선앤선:", search_count(m, "6118803751"), [l for l in m.locator("li:has-text('611-88-03751') >> visible=true").first.inner_text().split("\n") if "김은정" in l])
    print("김은정법인사업자 검색:", search_count(m, "김은정법인사업자"))
