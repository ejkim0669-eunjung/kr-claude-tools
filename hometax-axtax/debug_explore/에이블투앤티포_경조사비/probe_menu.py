# 읽기: 에이블 일반전표 화면의 '기능' 메뉴 항목만 펼쳐 보고 스크린샷 (누르지 않음)
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front(); sa.wait_for_timeout(2000)
    print("url", sa.url)
    btns = sa.evaluate("""() => [...document.querySelectorAll('button')].filter(b=>b.offsetParent).map(b=>[b.id,b.className.slice(0,40),b.innerText.trim().slice(0,20)]).filter(x=>x[0]||x[2])""")
    for b in btns: print("btn", b)
    sa.screenshot(path=os.path.join(D, "1_화면.png"))
    f = sa.locator("button#collect").filter(visible=True)
    if f.count():
        f.first.click(); sa.wait_for_timeout(1500)
        items = sa.evaluate("""() => [...document.querySelectorAll('li,a,span,button')].filter(e=>e.offsetParent && /엑셀|양식|서식|불러|업로드/.test(e.innerText||'') && (e.innerText||'').length<40).map(e=>[e.tagName,e.id,(e.innerText||'').trim()])""")
        for i in items: print("menu", i)
        sa.screenshot(path=os.path.join(D, "2_기능메뉴.png"))
