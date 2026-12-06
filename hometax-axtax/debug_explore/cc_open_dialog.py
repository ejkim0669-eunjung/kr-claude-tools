# 카드·현금 화면을 열자마자 떠 있는 창 글·버튼을 읽고 화면을 찍는다(누르지 않음). 금액 가림.
import sys; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        info = sc.evaluate(r"""()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/^\s*확인\s*$/.test(b.innerText)).map(b=>{
            let n=b; for(let i=0;i<8&&n.parentElement;i++){n=n.parentElement; if(n.innerText.length>30) break}
            return {cls:n.className, txt:n.innerText.slice(0,300)}})""")
        for d in info:
            print("창", d["cls"][:60], "|", w.mask(d["txt"]).replace("\n", " / "))
        sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\cc_open.png")
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
