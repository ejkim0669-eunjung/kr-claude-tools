"""①검색 검증(클리어뷰·선앤선 '담당 수임처 N' 숫자) ②'새 수임처' 창 열고 칸 이름만 읽기 — 저장·확인 누르지 않음, 입력값 안 읽음."""
import re, sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    box = m.get_by_placeholder(SEARCH_PH).first
    for k in ("클리어뷰", "611-88-03751", "선앤선"):
        box.fill(k); box.press("Enter"); time.sleep(3)
        t = m.locator("text=/담당 수임처/ >> visible=true").first.inner_text()
        print(k, "→", t.replace("\n", " ")[:30]); time.sleep(2)
    m.locator("text=새 수임처 >> visible=true").first.click(timeout=5000); time.sleep(3)
    m.screenshot(path=r"debug_explore\수임처등록\new1.png")
    info = m.evaluate("""()=>[...document.querySelectorAll('input,select,textarea,button,label,th,span')].filter(e=>e.offsetParent)
      .map(e=>e.tagName+':'+(e.type||'')+':'+(e.placeholder||e.innerText||'').trim().slice(0,25)).filter(s=>!s.endsWith(':'))""")
    print(len(info)); print("\n".join(dict.fromkeys(info)) [:4000])
