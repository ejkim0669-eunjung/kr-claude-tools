# -*- coding: utf-8 -*-
"""조사(읽기만): 회사 SmartA 회계 열기 → 결산재무제표 메뉴 링크 목록 → SACL0101 열기 → 기간 칸·창·응답 보기. 탭은 keep 이면 안 닫음."""
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
biz = open(os.path.join(HERE, "bizno.txt")).read().strip()
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    main = [pg for pg in ctx.pages if pg.url.startswith("https://www.wehago.com/#/main")][0]
    if main.locator("input[type=password]").count(): sys.exit("로그인 화면")
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    print("회계 버튼", btn.count())
    with ctx.expect_page(timeout=20000) as np: btn.first.click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    got = []
    sa.on("response", lambda r: got.append(r.url.split("/smarta/")[1][:90]) if "/smarta/" in r.url else None)
    sa.locator("a#menu_5").first.click(); sa.wait_for_timeout(1500)
    print("메뉴:", sa.evaluate("()=>[...document.querySelectorAll('a.text_link')].filter(a=>a.offsetWidth).map(a=>a.id+' '+a.textContent.trim())"))
    sa.locator("a#SACL0101.text_link").first.click(); sa.wait_for_timeout(7000)
    print("창:", [t[:200].replace("\n", " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible, [class*=Dialog]:visible").all_inner_texts()][:5])
    print("응답:", got[-15:])
    print("기간칸:", sa.evaluate("""()=>[...document.querySelectorAll('span.fakeinput, input, .fakebutton, [class*=select]')].filter(e=>e.offsetWidth&&e.getBoundingClientRect().top<230)
       .map(e=>e.tagName+'.'+String(e.className).slice(0,40)+' #'+e.id+' ['+(e.value||e.innerText||'').trim().slice(0,20)+']')"""))
    sa.screenshot(path=os.path.join(r"C:\Users\admin\AppData\Local\Temp\claude\s\550229113111\scratchpad", "sacl_open.png"))
    if "keep" not in sys.argv: sa.close()
