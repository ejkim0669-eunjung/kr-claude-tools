# 읽기: 코드변환 창에서 변경후 거래처 칸 입력 단계마다 화면 캡처 → 창 아래 '취소'. 저장 요청 감시
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    w = []; sa.on("request", lambda r: w.append(r.method + " " + r.url[-50:]) if r.method in ("PUT", "DELETE") or (r.method == "POST" and "search" not in r.url) else None)
    G = W.show_period(sa, "0101", "0630")
    h = [i for i, g in enumerate(G) if str(g.get("cd_acctit")) == "25300" and str(g.get("nm_remark") or "")[:3] in ("조의금", "축의금")]
    sa.evaluate(f"() => {{ const g=Grids.getActiveGrid(); g.checkAll(false); for (const r of {h}) g.checkRow(r, true); }}"); sa.wait_for_timeout(800)
    sa.locator("button#Trans").filter(visible=True).first.evaluate("e => e.click()"); sa.wait_for_timeout(2000)
    f = sa.locator("span.fakeinput", has_text="거래처코드, 거래처명으로 검색").filter(visible=True)
    print("칸", f.count())
    f.nth(1).click(); sa.wait_for_timeout(800)
    print("포커스", sa.evaluate("() => { const e=document.activeElement; const r=e.getBoundingClientRect(); return [e.tagName, e.className, e.id, Math.round(r.x), Math.round(r.y)]; }"))
    sa.screenshot(path=os.path.join(D, "15_a클릭.png"))
    sa.keyboard.insert_text("00387"); sa.wait_for_timeout(1500)
    sa.screenshot(path=os.path.join(D, "15_b입력.png"))
    print("포커스", sa.evaluate("() => { const e=document.activeElement; return [e.tagName, e.className, e.id, e.value]; }"))
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
    sa.screenshot(path=os.path.join(D, "15_c엔터.png"))
    print("포커스", sa.evaluate("() => { const e=document.activeElement; return [e.tagName, e.className, e.id]; }"))
    print("요청", w)
    b = [x for x in sa.locator("button.SAOverConfirm").filter(visible=True).all() if x.inner_text().strip() == "취소"]
    print("창 아래 취소", len(b))
    if b: b[0].evaluate("e => e.click()"); sa.wait_for_timeout(1200)
    sa.evaluate("() => Grids.getActiveGrid().checkAll(false)")
    print("닫은 뒤 요청", w)
