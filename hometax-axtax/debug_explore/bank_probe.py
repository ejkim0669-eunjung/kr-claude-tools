# 통장 화면 구조 조사 (조회만). 계좌번호·금액·상호는 출력하지 않는다(숫자는 9로 가림).
import sys, re, json; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1])
t = w.load_targets({row})[0]
M = lambda s: re.sub(r"\d", "9", str(s))[:60]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); cards = w.survey(sa)
    sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        print("계좌 select 수", sc.locator("select:visible").count(), "옵션수", [s.locator("option").count() for s in sc.locator("select:visible").all()])
        print("필터", [M(b.inner_text()).replace("\n"," ") for b in sc.locator("button.btn_filter:visible").all()])
        print("버튼", sorted(set(b.get_attribute("id") or "" for b in sc.locator("button:visible").all())))
        sc.locator("button.btn_filter:visible", has_text="가능").first.click(); sc.wait_for_timeout(2500)
        sc.locator("#oneTopRight").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
        info = sc.evaluate("""()=>{const g=Grids.getActiveGrid(); if(!g) return null;
          const cols=g.getColumns().map(c=>[c.name,c.fieldName,c.header&&c.header.text,c.visible]);
          const n=g.getItemCount(); const rows=[];
          for(let i=0;i<Math.min(n,4);i++){ rows.push(g.getValues(i)); }
          return {n, cols, rows}}""")
        print("줄수", info["n"])
        for c in info["cols"]: print("열", c)
        for r in info["rows"]:
            print("줄", {k: M(v) for k, v in r.items() if v not in (None, "")})
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
