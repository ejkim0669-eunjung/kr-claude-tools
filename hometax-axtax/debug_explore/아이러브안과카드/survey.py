# -*- coding: utf-8 -*-
"""아이러브안과 자동전표 카드(카드사) 매입 화면 읽기만 — 칸 이름·상태·계정·거래처 통계 → rows.json (금액 출력 안 함)."""
import importlib.util, json, os, sys, collections
sys.stdout.reconfigure(encoding="utf-8")
ROOT = r"C:\hometax-axtax"; HERE = os.path.dirname(os.path.abspath(__file__))
s = importlib.util.spec_from_file_location("au", os.path.join(ROOT, "wehago_autoslip_send_axtax.py"))
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)
ITEM = sys.argv[1] if len(sys.argv) > 1 else "신용카드(카드사)"
idx, _, name, biz = [x for x in au.load_targets(None) if "아이러브" in x[2]][0]
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
    mains = [pg for pg in ctx.pages if "wehago.com/#/main" in pg.url]
    if len(mains) != 1: sys.exit(f"위하고 메인 탭 {len(mains)}개")
    sa = au.open_smarta(ctx, mains[0], biz, name, idx)
    try:
        cs = au.survey(sa)
        for c in cs: print("카드", c[0], c[1], c[3], c[4], "건")
        cards = sa.locator("a.data_svc_card")
        hit = [k for k, tx in enumerate(cards.all_inner_texts()) if au.parse_card(tx)[:2] == (ITEM, "매입")]
        if len(hit) != 1: sys.exit(f"{ITEM} 매입 카드 {len(hit)}개 — 멈춤")
        with ctx.expect_page(timeout=20000) as np: cards.nth(hit[0]).click()
        sc = np.value
        try:
            sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
            au.cc_prepare(sc, "매입", "0101")
            sc.wait_for_timeout(1000)
            info = sc.evaluate("""()=>{const out=[];for(const g of Object.values(Grids.grids||{})){}
              const g=Grids.getActiveGrid(); if(!g) return null;
              const n=g.getItemCount(); const rows=[]; for(let i=0;i<n;i++) rows.push(g.getValues(i));
              const cols=g.getColumns().map(c=>[c.name,(c.header&&c.header.text)||'',c.visible]); return {cols,rows}}""")
            if not info: sys.exit("그리드 없음")
            print("칸", [(c[0], c[1]) for c in info["cols"] if c[2]])
            rows = info["rows"]; print("줄", len(rows))
            json.dump(rows, open(os.path.join(HERE, "rows.json"), "w", encoding="utf-8"), ensure_ascii=False)
            C = collections.Counter
            print("상태", C(str(r.get("ty_jungstat")) for r in rows))
            print("차변", C((r.get("cd_acctit_cha"), r.get("nm_acctit_cha")) for r in rows).most_common(40))
            print("원장·이사 거래처", C((r.get("cd_trade"), r.get("nm_trade")) for r in rows if any(w in str(r.get("nm_trade")) for w in ("원장", "이사"))))
        finally:
            sc.close()
    finally:
        sa.close()
