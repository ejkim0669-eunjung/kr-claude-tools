# 마감 신고서 확인 창 '확인' → 신고서 화면·응답 저장 (읽기만) — 2026-12-10
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
got = []
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    v = [pg for pg in c.pages if "SAVF0101" in pg.url][0]; v.bring_to_front()
    def on(r):
        try:
            if "json" in (r.headers.get("content-type") or ""): got.append({"url": r.url, "m": r.request.method, "body": r.json()})
        except Exception: pass
    v.on("response", on)
    msg = v.get_by_text("마감되어 있습니다", exact=False).locator("visible=true")
    if msg.count() < 1: raise SystemExit("마감 확인 창 없음 — 멈춤")
    v.get_by_role("button", name="확인", exact=True).locator("visible=true").last.click(); v.wait_for_timeout(8000)
    print("주소", v.url.split("?")[0][-40:], "| 다른 창 글자", [t[:200] for t in v.get_by_text("하시겠습니까", exact=False).locator("visible=true").all_inner_texts()])
    v.screenshot(path=os.path.join(HERE, "SAVF_마감본.png"))
json.dump(got, open(os.path.join(HERE, "SAVF_마감본_응답.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
for g in got: print(g["m"], g["url"].split("?")[0][-70:])
