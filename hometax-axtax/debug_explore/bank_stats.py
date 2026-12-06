# 통장 필터별 줄 통계 (조회만). 이름·금액·계좌는 찍지 않는다.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1])
t = w.load_targets({row})[0]
STATS = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const out=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
    out.push({st:String(v.ty_jungstat), code:!!String(v.cd_trade||'').trim(), sang:String(v.nm_sang_acctit||''),
      io: Number(v.deposit_amount)>0?'입금':Number(v.withdraw_amount)>0?'출금':'0', bal: v.deal_abstract==='전일잔액',
      good2: String(v.nm_good||'').trim().length>=2})}
  return out}"""
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        sel = sc.locator("select:visible").first
        opts = sel.locator("option").all_inner_texts()
        print("계좌옵션", len(opts), ["전체" in o for o in opts], "선택된", sel.evaluate("s=>s.selectedIndex"))
        for oi in range(len(opts)):
          if oi:
            sel.select_option(index=oi); sc.wait_for_timeout(3500)
          for name in ("가능", "미추천"):
            sc.locator("button.btn_filter:visible", has_text=re.compile(rf"^\s*{name}")).first.click(); sc.wait_for_timeout(2500)
            sc.locator("#oneTopRight").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
            rs = [r for r in sc.evaluate(STATS) if not r["bal"]]
            c = collections.Counter((r["st"], "코드있음" if r["code"] else "코드없음", r["sang"] or "상대계정없음", r["io"]) for r in rs)
            print(f"계좌{oi}", name, len(rs)); [print("  ", k, v) for k, v in c.items()]
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
