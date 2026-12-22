"""태그등록 창 '수임처정보' 칸에 김은정법인 + Enter → 칩 확인 → [등록] → 태그 검색 재확인."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    dlg = m.locator("div:has(> div > h1:has-text('태그등록')), div:has(h1:has-text('태그등록'))").last
    lab = m.locator("text=수임처정보 >> visible=true").first.bounding_box()
    # 수임처정보 글자 아래 큰 칸 안쪽을 누름
    m.mouse.click(lab["x"] + 200, lab["y"] + lab["height"] + 40); time.sleep(0.5)
    print("포커스:", m.evaluate("()=>{const e=document.activeElement;return e.tagName+'|'+(e.className||'')}"))
    m.keyboard.type("김은정법인", delay=60); m.keyboard.press("Enter"); time.sleep(0.8)
    chips = m.evaluate("()=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()==='김은정법인').length")
    print("칩 수:", chips)
    m.screenshot(path=r"debug_explore\수임처등록\tag4.png")
