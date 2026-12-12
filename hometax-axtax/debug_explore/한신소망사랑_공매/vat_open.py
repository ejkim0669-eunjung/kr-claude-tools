# 부가가치세신고서 화면 열기 → 뜨는 창·화면 캡처, 응답 json 저장 (누르는 건 메뉴 추천 하나뿐) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
HERE = os.path.dirname(os.path.abspath(__file__))
got = []
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    def on(r):
        try:
            if "json" in (r.headers.get("content-type") or ""): got.append({"url": r.url, "m": r.request.method, "body": r.json()})
        except Exception: pass
    sa.on("response", on)
    it = sa.locator("a:visible", has_text="부가가치세신고서")
    if it.count() != 1: raise SystemExit(f"추천 {it.count()}개 — 멈춤")
    it.first.click(); sa.wait_for_timeout(8000)
    print("주소", sa.url.split("?")[0])
    print("창", [t[:300] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible, [class*=commonDialog]:visible").all_inner_texts()])
    sa.screenshot(path=os.path.join(HERE, "부가세신고서_열자마자.png"))
json.dump(got, open(os.path.join(HERE, "부가세신고서_응답.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
for g in got: print(g["m"], g["url"].split("?")[0][-60:])
