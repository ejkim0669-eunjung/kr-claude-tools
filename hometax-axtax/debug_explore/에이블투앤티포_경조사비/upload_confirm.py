# ★쓰기(사용자 '실제 저장' 2026-12-11): 미리보기 40줄 다시 확인 → 업로드 창 '확인(enter)' 클릭(키보드 안 씀) → 뜨는 창 글만 읽고 멈춤
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    sa.bring_to_front()
    n = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getRowCount()")
    print("미리보기 행", n)
    if n != 40: sys.exit("미리보기 40줄 아님 — 멈춤")
    reqs = []
    sa.on("request", lambda r: reqs.append(r.method + " " + r.url.split("?")[0][-80:]) if r.method in ("POST", "PUT", "DELETE") else None)
    b = [x for x in sa.locator("button", has_text="확인(enter)").filter(visible=True).all()]
    if len(b) != 1: sys.exit(f"확인 버튼 {len(b)}개 — 멈춤")
    b[0].evaluate('e => e.click()'); sa.wait_for_timeout(5000)  # 버튼이 창 아래(화면 밖)라 DOM click
    sa.screenshot(path=os.path.join(D, "9_확인뒤.png"))
    print("요청", reqs[:20])
    print(sa.evaluate("""() => [...document.querySelectorAll('div,p,span')].filter(e=>e.offsetParent && e.childElementCount==0 && /건|저장|완료|변환|확인|하시겠|오류|실패/.test(e.innerText||'') && (e.innerText||'').length<120).map(e=>e.innerText.trim())"""))
