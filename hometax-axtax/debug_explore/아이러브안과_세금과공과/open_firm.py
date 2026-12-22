# 위하고 메인에서 상호+번호 줄로 SmartA 회계 탭을 열어 둠(명단에 없는 회사 — firm_tab 이 열린 탭을 씀), 2026-12-20
# python -I open_firm.py 상호 사업자번호
import sys, re
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import wehago_main, is_login, CDP
sys.stdout.reconfigure(encoding="utf-8")
FIRM, BIZ = sys.argv[1], sys.argv[2]
head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    if [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and FIRM in head(x)]: print("이미 열림"); raise SystemExit
    m = wehago_main(c)
    for x in m.locator("button.mainDialog2__close:visible").all(): x.click(); m.wait_for_timeout(800)
    box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호")); box.fill(""); m.wait_for_timeout(300); box.fill(FIRM); box.press("Enter"); m.wait_for_timeout(4000)
    b = m.locator("button.btn_quick:visible", has_text="회계")
    rowtxt = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
    hit = [i for i in range(b.count()) if re.match(rf"\s*(\[[^\]]*\]\s*)?{re.escape(FIRM)}\s+{BIZ}", b.nth(i).evaluate(rowtxt))]
    if len(hit) != 1: raise SystemExit(f"'{FIRM} {BIZ}' 줄 {len(hit)}개")
    with c.expect_page(timeout=60000) as np: b.nth(hit[0]).click()
    s = np.value; s.wait_for_load_state("domcontentloaded"); s.wait_for_timeout(7000)
    if is_login(s) or FIRM not in head(s): raise SystemExit("로그인 화면이거나 다른 회사")
    print("열림:", " ".join(head(s).split())[:50])
