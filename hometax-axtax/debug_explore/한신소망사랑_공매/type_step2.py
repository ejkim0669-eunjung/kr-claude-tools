# ★쓰기 2단계: 불공제사유 '0.토지의 자본적 지출관련' 선택 → 아래 분개 읽기 — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    dlg = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="불공제사유선택")
    if dlg.count() != 1:
        raise SystemExit("불공제사유 창이 없음 — 멈춤")
    it = dlg.get_by_text("0.토지의 자본적 지출관련", exact=True)
    if it.count() != 1:
        raise SystemExit(f"사유 항목 {it.count()}개 — 멈춤")
    it.click(); sa.wait_for_timeout(800)
    sa.screenshot(path=os.path.join(HERE, "사유_고름.png"))
    dlg.locator("button", has_text="선택").first.click(); sa.wait_for_timeout(3000)
    sa.screenshot(path=os.path.join(HERE, "사유_선택후.png"))
    print("창", [t[:200] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
