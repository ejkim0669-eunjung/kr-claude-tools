"""끝날 칸 달력: 오른쪽 달력을 2026.12 로 옮겨 31 → 달력 '확인' → 값 읽기. 수임처 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
LEAF = """([t])=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()===t)
 .map(e=>{const b=e.getBoundingClientRect();return [b.x+b.width/2,b.y+b.height/2]})"""
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    if not m.locator("text=선택 기간 >> visible=true").count():
        pick.nth(1).locator("button[tabindex='-1']").click(); time.sleep(1)
    heads = m.locator("text=/^20\\d\\d\\.\\d\\d$/ >> visible=true")
    hb = sorted([(heads.nth(i).bounding_box(), heads.nth(i).inner_text()) for i in range(heads.count())], key=lambda z: z[0]["x"])
    print("머리", [h for _, h in hb])
    rb, rt = hb[-1]
    if rt != "2026.12":
        m.mouse.click(rb["x"] + rb["width"]/2 - 82, rb["y"] + rb["height"]/2); time.sleep(0.7)   # 오른쪽 '«' 1년 뒤로
        hb = sorted([(heads.nth(i).bounding_box(), heads.nth(i).inner_text()) for i in range(heads.count())], key=lambda z: z[0]["x"]); rb, rt = hb[-1]
    print("오른쪽", rt); assert rt == "2026.12"
    c31 = [pt for pt in m.evaluate(LEAF, ["31"]) if abs(pt[0] - (rb["x"] + rb["width"]/2)) < 130 and 40 < pt[1] - rb["y"] < 200]
    print("31", c31); m.mouse.click(*c31[0]); time.sleep(0.7)
    print("선택:", m.evaluate("()=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&/^\\d+일$/.test(e.innerText.trim())).map(e=>e.innerText)"))
    m.locator("button:has-text('확인') >> visible=true").last.click(); time.sleep(0.8)
    print("회계기간", txt(0), "~", txt(1), "기수", m.locator("#entCnt").input_value())
