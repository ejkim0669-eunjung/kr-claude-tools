# 아이러브안과의원 2026 일반전표 1~12월 읽기(읽기만) — 2026-12-16
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
from axtax_common import wehago_main, is_login
sys.stdout.reconfigure(encoding="utf-8")
FIRM, BIZ = "아이러브안과의원", "139-99-61707"
W.FIRM = FIRM
HERE = os.path.dirname(os.path.abspath(__file__))
head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and FIRM in head(x) and "(급여)" not in head(x)]
    if not sa:   # ilove_card_axtax.open_card_tab 과 같은 방법 — 상호+번호 줄로 고름
        m = wehago_main(c)
        box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
        box.fill(""); m.wait_for_timeout(300); box.fill(FIRM); box.press("Enter"); m.wait_for_timeout(4000)
        b = m.locator("button.btn_quick:visible", has_text="회계")
        rowtxt = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
        hit = [i for i in range(b.count()) if re.match(rf"\s*{FIRM}\s+{BIZ}", b.nth(i).evaluate(rowtxt))]
        if len(hit) != 1:
            raise SystemExit(f"검색 결과 '{FIRM} {BIZ}' 줄 {len(hit)}개 — 멈춤")
        with c.expect_page(timeout=60000) as np:
            b.nth(hit[0]).click()
        s = np.value; s.wait_for_load_state("domcontentloaded"); s.wait_for_timeout(7000)
        if is_login(s) or FIRM not in head(s) or "(급여)" in head(s):
            raise SystemExit("SmartA 가 로그인 화면이거나 다른 회사 — 멈춤")
    sa = W.open_slip(c); sa.bring_to_front()
    print("머리:", " ".join(head(sa).split())[:80])
    rows = W.show_period(sa, "0101", "1231")
json.dump(rows, open(os.path.join(HERE, "일반전표_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
print("줄", len(rows)); print("칸", list(rows[0].keys()) if rows else "-")
