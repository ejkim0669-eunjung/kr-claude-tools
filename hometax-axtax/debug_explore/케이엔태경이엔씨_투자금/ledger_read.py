# 계정별원장(SABK0107) 21400 조회, 응답 json 저장(읽기만) — 2026-12-10
import sys, os, json
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
got = []
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "/account/SABK0107" in pg.url][0]
    sa.bring_to_front()
    def on(r):
        try:
            if "json" in (r.headers.get("content-type") or ""):
                got.append({"url": r.url, "body": r.json()})
        except Exception:
            pass
    sa.on("response", on)
    sa.mouse.click(745, 235); sa.wait_for_timeout(800)
    sa.keyboard.type("21400", delay=80); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(HERE, "원장_계정입력.png"))
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    sa.screenshot(path=os.path.join(HERE, "원장_조회.png"))
json.dump(got, open(os.path.join(HERE, "원장_응답.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
for g in got:
    b = g["body"]; n = len(b) if isinstance(b, list) else (len(b.get("resultData") or []) if isinstance(b, dict) and isinstance(b.get("resultData"), list) else "-")
    print(g["url"].split("?")[0][-60:], n)
