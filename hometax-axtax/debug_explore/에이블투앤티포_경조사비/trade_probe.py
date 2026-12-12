# 읽기: 경조 미지급금 첫 줄 거래처 칸에 '이태희' 쳐서 추천 목록만 보고 취소(Enter 안 누름)
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    G = W.show_period(sa, "0101", "0630")
    h = [i for i, g in enumerate(G) if str(g.get("cd_acctit")) == "25300" and g.get("nm_trade") == "이태희" and not str(g.get("cd_trade") or "").strip()
         and str(g.get("nm_remark") or "")[:3] in ("조의금", "축의금")]
    print("대상 줄", len(h))
    i = h[0]
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(800)
    sa.keyboard.insert_text("이태희"); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(D, "10_거래처추천.png"))
    print(sa.evaluate("""() => [...document.querySelectorAll('li,tr,div')].filter(e=>e.offsetParent && e.childElementCount<6 && /이태희/.test(e.innerText||'') && (e.innerText||'').length<80).map(e=>e.innerText.replace(/\\n/g,' | ')).slice(0,15)"""))
    sa.evaluate("() => { try { Grids.getActiveGrid().cancel(); } catch(e) {} }"); sa.wait_for_timeout(800)
    G2 = W.show_period(sa, "0101", "0630")
    print("취소 뒤 그 줄", G2[i].get("cd_trade"), G2[i].get("nm_trade"), G2[i].get("nm_remark"))
