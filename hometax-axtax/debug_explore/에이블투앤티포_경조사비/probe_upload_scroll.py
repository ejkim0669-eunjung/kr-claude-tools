# 읽기: 업로드 창 그리드 가로 스크롤바만 끌어서 오른쪽 칸 이름 스크린샷
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    sa.bring_to_front()
    print(sa.viewport_size)
    sa.screenshot(path=os.path.join(D, "7_전.png"))
    for i, x in enumerate((1100, 1560)):
        sa.mouse.move(600, 657); sa.mouse.down(); sa.mouse.move(x, 657, steps=8); sa.mouse.up(); sa.wait_for_timeout(600)
        sa.screenshot(path=os.path.join(D, f"7_오른쪽{i}.png"), clip={"x": 340, "y": 280, "width": 1260, "height": 400})
