# 읽기: 열려 있는 '일반전표 엑셀 업로드' 창의 칸 이름 전부·아래쪽 글·다운로드 링크
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    dlg = sa.locator("text=일반전표 엑셀 업로드").first
    print("창 있음", dlg.count())
    print(sa.evaluate("""() => { const h=[...document.querySelectorAll('*')].find(e=>e.childElementCount==0&&e.innerText&&e.innerText.trim()=='일반전표 엑셀 업로드');
      let box=h; for(let i=0;i<8&&box;i++){ if(box.getBoundingClientRect().height>600) break; box=box.parentElement; }
      return (box||document.body).innerText.slice(0,4000); }"""))
    print("links:", sa.evaluate("""() => [...document.querySelectorAll('a[href],[download]')].filter(e=>/xls|양식|서식|download/i.test((e.href||'')+(e.innerText||''))).map(e=>(e.innerText||'').trim()+' '+e.href)"""))
    # 그리드 머리글 전부(가로 스크롤 너머)
    print("cols:", sa.evaluate("""() => { try { const gs=Grids.getActiveGrid? [Grids.getActiveGrid()]:[]; return gs.map(g=>g.getColumns().map(c=>(c.header&&c.header.text)||c.name)); } catch(e){ return String(e);} }"""))
    sa.mouse.wheel(0, 0)
    sa.locator("text=변환옵션").first.scroll_into_view_if_needed(); sa.wait_for_timeout(500)
    sa.keyboard.press("End") if False else None
    sa.screenshot(path=os.path.join(D, "4_창아래.png"))
