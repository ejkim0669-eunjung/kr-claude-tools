# 본점 세무법인 역삼 통장(SAAC0107) '기능 → 엑셀서식 불러오기' 창의 계좌 목록만 읽고 취소(아무것도 안 올림)
import sys, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
mask = lambda s: re.sub(r"\d{6,}", "#", s)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sc = [x for x in c.pages if "SAAC0107" in x.url and x.title().endswith(" - 세무법인 역삼")][0]
    sc.bring_to_front()
    sc.locator("button#collect:visible").first.click(); sc.wait_for_timeout(1500)
    sc.locator("li:visible, a:visible, button:visible").filter(has_text=re.compile(r"^\s*엑셀서식 불러오기\s*$")).last.click(); sc.wait_for_timeout(2500)
    dl_ = sc.locator("[class*=Dialog]:visible, [role=dialog]:visible")
    for k in range(dl_.count()):
        print("창 글:", mask(dl_.nth(k).inner_text())[:900].replace("\n", " | "))
    sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\011029150996\scratchpad\load.png")
    cancel = dl_.last.locator("button:visible", has_text=re.compile(r"^\s*취소"))
    if cancel.count():
        cancel.last.click(); print("취소로 닫음")
    else:
        print("!! 취소 버튼 못 찾음 — 창 열린 채")
