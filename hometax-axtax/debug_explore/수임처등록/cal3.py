"""달력 동작 조사: 시작 칸 달력 열고 한 번 누를 때마다 '선택 기간'·칸 값 읽기. 마지막에 확인."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
sys.path.insert(0, r"C:\hometax-axtax\debug_explore\수임처등록"); from cal2 import JS
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    pick.nth(0).locator("button[tabindex='-1']").click(); time.sleep(1)
    info = lambda: m.evaluate("()=>{const e=[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.includes('선택 기간'));return e.map(x=>x.innerText)}")
    print("열림", info(), txt(0), txt(1))
    # 왼쪽 달력 머리 확인
    for t in ("4", "31"):
        c = m.evaluate(JS, t); m.mouse.click(*c[0]); time.sleep(0.6); print(t, "누름 →", info(), txt(0), txt(1))
    m.screenshot(path=r"debug_explore\수임처등록\cal3.png")
