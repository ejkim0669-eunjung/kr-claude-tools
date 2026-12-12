# 읽기: 자세히보기 팝업 '확인'으로 닫고, 업로드 창 그리드 칸 이름 전부 읽기
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    b = sa.locator("button", has_text="확인").filter(visible=True)
    print("확인 버튼", [x.inner_text() for x in b.all()])
    for x in b.all():
        if x.inner_text().strip() == "확인": x.click(); sa.wait_for_timeout(800); break
    print(sa.evaluate("""() => { const out=[]; for (const g of (window.Grids&&Grids.getGrids? Grids.getGrids():[])) { try{ out.push(g.getColumns().map(c=>(c.header&&c.header.text)||c.name)); }catch(e){} } return out; }"""))
    hdr = sa.evaluate("""() => { const t=[...document.querySelectorAll('*')].filter(e=>e.childElementCount==0&&(e.innerText||'').trim()=='일반전표 엑셀 업로드')[0]; let b=t; while(b.parentElement&&b.getBoundingClientRect().height<500) b=b.parentElement;
      return [...b.querySelectorAll('th,[class*=header] [class*=cell],td')].map(e=>(e.innerText||'').trim()).filter(Boolean).slice(0,60); }""")
    print(hdr)
    print([k for k in sa.evaluate("() => Object.keys(window).filter(k=>/grid/i.test(k))")])
