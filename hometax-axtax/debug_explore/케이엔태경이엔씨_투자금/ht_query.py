# 전자세금계산서 목록조회(조회만): 매입, 기간기준 선택, 상호 에스알 → 표 읽기 — 2026-12-10
# python -I ht_query.py 발급일자 2026-07-01 2026-07-31
import sys, os, json
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
kind, s, e = sys.argv[1:4]
P = "#mf_txppWframe_"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = [x for x in c.pages if "hometax.go.kr" in x.url][-1]
    assert "489-88-02946" in pg.inner_text("body"), "조회 사업자가 케이엔태경 아님"
    pg.locator(f"{P}radio7_input_1").evaluate("e=>e.click()"); pg.wait_for_timeout(1500)
    print("기간 선택지", pg.eval_on_selector(f"{P}selectbox11", "e=>[...e.options].map(o=>o.text)"))
    pg.select_option(f"{P}selectbox11", label=kind); pg.wait_for_timeout(500)
    for sel, v in ((f"{P}inqrDtStrt_input", s), (f"{P}inqrDtEnd_input", e)):
        pg.fill(sel, v.replace("-", "")); pg.wait_for_timeout(300)
    pg.fill(f"{P}tnmNmInput", "에스알"); pg.wait_for_timeout(300)
    print("넣은 값", pg.input_value(f"{P}inqrDtStrt_input"), pg.input_value(f"{P}inqrDtEnd_input"))
    pg.locator(f"{P}btnSearch, {P}trigger50").first if False else None
    btn = pg.locator("[id^='mf_txppWframe']:visible", has_text="조회").filter(has_not_text="목록").locator("visible=true")
    b = pg.get_by_role("button", name="조회", exact=True).locator("visible=true")
    print("조회 버튼", b.count()); b.first.click(); pg.wait_for_timeout(5000)
    pg.screenshot(path=os.path.join(HERE, f"홈택스_조회_{kind}.png"), full_page=True)
    hs = pg.evaluate("()=>[...document.querySelectorAll('th')].filter(t=>t.offsetParent).map(t=>t.innerText.trim()).filter(Boolean)")
    rows = pg.evaluate("()=>[...document.querySelectorAll('tr')].filter(t=>t.offsetParent&&/에스알/.test(t.innerText)).map(t=>[...t.querySelectorAll('td')].map(d=>d.innerText.trim()))")
json.dump({"hs": hs, "rows": rows}, open(os.path.join(HERE, f"홈택스_에스알_{kind}.json"), "w", encoding="utf-8"), ensure_ascii=False)
print("머리", hs[-25:]); print("줄", len(rows))
