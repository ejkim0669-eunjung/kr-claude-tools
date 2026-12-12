# 본점 통장(2.엑셀 cms 이체) '가능' 줄의 '관리' 칸을 눌러 뜨는 창 보기(저장 안 함, 취소로 닫음)
import sys, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_autoslip_send_axtax as au
from playwright.sync_api import sync_playwright
mask = lambda s: re.sub(r"\d{6,}", "#", s)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sc = [x for x in c.pages if "SAAC0107" in x.url and x.title().endswith(" - 세무법인 역삼")][0]
    sc.bring_to_front()
    assert "cms 이체" in sc.locator("select").first.inner_text()
    au.bank_filter(sc, "가능")
    rows = sc.evaluate(au.BANK_ROWS, "1")
    print("가능 줄", len(rows), [(r["key"][:8], r["sang"]) for r in rows])
    assert au.click_cell(sc, rows[0]["key"], "manage", "oneTopRight")
    sc.wait_for_timeout(1500)
    sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\011029150996\scratchpad\manage1.png")
    for d in sc.locator("[class*=Dialog]:visible").all():
        print("창:", mask(d.inner_text())[:500].replace("\n", " | ")); print(" 버튼", [t.strip() for t in d.locator("button:visible").all_inner_texts()])
