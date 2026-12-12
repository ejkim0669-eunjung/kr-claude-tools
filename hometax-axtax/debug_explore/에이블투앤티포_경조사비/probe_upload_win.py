# 읽기: '엑셀올리기' 창만 열어 보고 버튼 목록·스크린샷 (파일 선택 창이 뜨면 가로채고 아무 파일도 안 줌)
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    fc = []
    sa.on("filechooser", lambda f: fc.append(1))
    if not sa.locator("text=엑셀올리기").filter(visible=True).count():
        sa.locator("button#collect").filter(visible=True).first.click(); sa.wait_for_timeout(1500)
    sa.locator("a", has_text="엑셀올리기").filter(visible=True).first.click(); sa.wait_for_timeout(3000)
    print("파일 선택 창 가로챔", len(fc))
    print(sa.evaluate("""() => [...document.querySelectorAll('button,a,label,h1,h2,h3,.title,p,li,th')].filter(e=>e.offsetParent && (e.innerText||'').trim() && (e.innerText||'').length<60 && e.getBoundingClientRect().x>300).map(e=>e.tagName+':'+(e.innerText||'').trim().replace(/\\n/g,' ')).slice(-80).join('\\n')"""))
    sa.screenshot(path=os.path.join(D, "3_엑셀올리기.png"))
