# 카드 매입 화면: 대변계정 빈 줄·카드별 대변계정 세기(읽기만). 숫자 가림. 사용: python -I debug_explore\cc_dae_blank_probe.py 명단번호
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1]); t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == ("신용카드(국세청)", "매입")][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        w.cc_prepare(sc, "매입", f"{w.START_MONTH[t[1]]:02d}01")
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(w.CC_ROWS) or []
        print("줄", len(rows), "상태", collections.Counter(r["st"] for r in rows))
        print("대변계정 코드별(미전송)", collections.Counter(r["daecd"] or "빈칸" for r in rows if r["st"] != "2"))
        ks = sc.evaluate("()=>Object.keys(Grids.getActiveGrid().getValues(0))"); print("칸 이름", [k for k in ks if 'trade' in k or 'dae' in k])
        tr = sc.evaluate("()=>{const g=Grids.getActiveGrid();const c={};for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);if(String(v.ty_jungstat)==='2')continue;"
                         "const k=['cd_ctrade','nm_ctrade'].map(k=>k+'='+(String(v[k]||'').trim()?'있음':'빈칸')).join(',');c[k]=(c[k]||0)+1}return c}")
        print("대변 거래처 칸(미전송)", tr)
        cut = sys.argv[2] if len(sys.argv) > 2 else "20261001"
        print(f"{cut}~ 국세청 공제구분×유형", collections.Counter((r["gj"], r["mth"]) for r in rows if r["da"] >= cut))
        print("유형별(미전송)", collections.Counter(r["mth"] for r in rows if r["st"] != "2"))
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
