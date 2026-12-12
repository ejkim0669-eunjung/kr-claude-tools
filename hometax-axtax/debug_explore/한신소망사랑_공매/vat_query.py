# SAVF0101 부가가치세신고서 기간 2026.04~06 조회 → 창 있으면 멈춤, 화면 캡처·응답 저장 (읽기만) — 2026-12-10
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
    boxes = v.locator(".fake_inputbox:visible").filter(has=v.locator(".fakeinput", has_text="2026."))
    print("기간 칸", boxes.count())
    if boxes.count() != 2: raise SystemExit("기간 칸 2개 아님 — 멈춤")
    for k, mm in enumerate(("04", "06")):
        boxes.nth(k).click(); v.wait_for_timeout(500); v.keyboard.type(mm, delay=100); v.keyboard.press("Tab"); v.wait_for_timeout(800)
    print("기간", [t.strip() for t in boxes.all_inner_texts()])
    dl = v.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()
    if dl: v.screenshot(path=os.path.join(HERE, "SAVF_기간창.png")); raise SystemExit(f"기간 넣자 창 {[t[:300] for t in dl]} — 멈춤")
    v.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); v.wait_for_timeout(6000)
    dl = v.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()
    print("조회 뒤 창", [t[:400] for t in dl])
    v.screenshot(path=os.path.join(HERE, "SAVF_조회.png"))
json.dump(got, open(os.path.join(HERE, "SAVF_응답.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
for g in got: print(g["m"], g["url"].split("?")[0][-70:])
