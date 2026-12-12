# 미리보기만: 엑셀올리기 창에 파일을 넣고 미리보기 표를 읽어 대조. ★'확인(enter)'은 누르지 않음, 키보드 안 씀, 저장 요청 감시
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
F = os.path.join(os.path.expanduser("~"), "Desktop", "에이블투앤티포_경조사비_업로드_20261211.xls")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    writes = []
    sa.on("request", lambda r: writes.append(r.method + " " + r.url[:120]) if r.method in ("POST", "PUT", "DELETE") else None)
    if not sa.locator("text=일반전표 엑셀 업로드").filter(visible=True).count():
        sa.locator("button#collect").filter(visible=True).first.click(); sa.wait_for_timeout(1500)
        sa.locator("a", has_text="엑셀올리기").filter(visible=True).first.click(); sa.wait_for_timeout(3000)
    inp = sa.locator("input[type=file]")
    print("파일 칸", inp.count())
    inp.last.set_input_files(F); sa.wait_for_timeout(5000)
    sa.screenshot(path=os.path.join(D, "8_미리보기.png"))
    # 열린 창 글(알림 등)
    print(sa.evaluate("""() => [...document.querySelectorAll('.WSC_LUXAlert, .LUX_basic_dialog, [role=dialog], [class*=alert]')].filter(e=>e.offsetParent).map(e=>e.innerText.slice(0,300))"""))
    # 미리보기 그리드: 페이지의 모든 RealGrid 중 행 수가 40 인 것
    rows = sa.evaluate("""() => { const out=[]; document.querySelectorAll('canvas').forEach(()=>{}); 
       const gv = (window.RealGrid && RealGrid.getGridInstances) ? RealGrid.getGridInstances() : null; return gv ? gv.length : 'no api'; }""")
    print("grid api", rows)
    print("저장·전송 요청:", len(writes)); [print(" ", w) for w in writes[:20]]
