# 읽기: 다운로드센터 탭 닫고, 엑셀올리기 창 다시 열어 창 글 전부 + '자세히보기' 내용 읽기 (파일은 안 고름)
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
JS = """() => { const t=[...document.querySelectorAll('*')].filter(e=>e.childElementCount==0&&(e.innerText||'').trim()=='일반전표 엑셀 업로드');
  if(!t.length) return 'no dialog'; let b=t[0]; while(b.parentElement && b.getBoundingClientRect().height<500) b=b.parentElement; return b.innerText; }"""
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    for pg in c.pages:
        if "downloadcenter" in pg.url: pg.close()
    sa = W.open_slip(c); sa.bring_to_front()
    sa.on("filechooser", lambda f: print("파일창 뜸 — 아무것도 안 고름"))
    if not sa.locator("text=일반전표 엑셀 업로드").filter(visible=True).count():
        sa.locator("button#collect").filter(visible=True).first.click(); sa.wait_for_timeout(1500)
        sa.locator("a", has_text="엑셀올리기").filter(visible=True).first.click(); sa.wait_for_timeout(3000)
    print(sa.evaluate(JS))
    print("=== 자세히보기")
    pages0 = len(c.pages)
    sa.locator("button", has_text="자세히보기").filter(visible=True).first.click(); sa.wait_for_timeout(3000)
    if len(c.pages) > pages0:
        np = c.pages[-1]; np.wait_for_timeout(3000); print("새 탭", np.url); print(np.evaluate("()=>document.body.innerText")[:3000]); np.screenshot(path=os.path.join(D, "6_자세히.png"), full_page=True)
    else:
        print(sa.evaluate("() => [...document.querySelectorAll('div')].filter(e=>e.offsetParent&&e.getBoundingClientRect().height>200&&/양식|서식|다운/.test(e.innerText)).map(e=>e.innerText).sort((a,b)=>a.length-b.length)[0]"))
        sa.screenshot(path=os.path.join(D, "6_자세히.png"))
