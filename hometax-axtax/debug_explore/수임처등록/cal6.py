"""범위 달력: 왼쪽=시작 4일, 오른쪽=끝 — 오른쪽 '«'(1년 뒤로)로 2026.12 만든 뒤 31일, 달력 '확인'. 수임처 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
LEAF = """([t])=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()===t)
 .map(e=>{const b=e.getBoundingClientRect();return [b.x+b.width/2,b.y+b.height/2]})"""
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    lh = m.locator("text='2026.12' >> visible=true").first.bounding_box()
    rh = m.locator("text='2027.12' >> visible=true").first.bounding_box()
    inbox = lambda pt, h: abs(pt[0] - (h["x"] + h["width"]/2)) < 130 and 40 < pt[1] - h["y"] < 200
    four = [pt for pt in m.evaluate(LEAF, ["4"]) if inbox(pt, lh)]
    print("왼쪽 4", four); m.mouse.click(*four[0]); time.sleep(0.7)
    # 오른쪽 머리 왼편의 '«' = 머리 중심에서 왼쪽 약 92px(CSS)
    cx, cy = rh["x"] + rh["width"]/2, rh["y"] + rh["height"]/2
    btn = m.evaluate("([x,y])=>{const e=document.elementFromPoint(x,y);return e&&(e.innerText||e.className)}", [cx - 82, cy]); print("« 자리:", btn)
    m.mouse.click(cx - 82, cy); time.sleep(0.7)
    heads = [t for t in m.locator("text=/^20\\d\\d\\.\\d\\d$/ >> visible=true").all_inner_texts()]; print("머리:", heads)
    m.screenshot(path=r"debug_explore\수임처등록\cal6a.png")
