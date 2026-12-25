# -*- coding: utf-8 -*-
"""조사용(읽기만): 신용카드(매출) 여신 화면 SAAC0105 그리드 칸 이름·한 줄 값(금액 칸은 가림) → json.
사용: python -I card_sales_probe.py 명단번호   (명단 = 김은정 담당거래처.xlsx, wehago_collect 의 load_targets)"""
import os, sys, re, json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_collect_axtax as C
import wehago_autoslip_send_axtax as A
from playwright.sync_api import sync_playwright

row = int(sys.argv[1])
(idx, name, biz), = C.load_targets({row})
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), f"card_sales_probe_{row}.json")
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = A.open_smarta(ctx, main, biz, name)
    try:
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(2500)
        cards = [A.parse_card(t) for t in sa.locator("a.data_svc_card").all_inner_texts()]
        print("카드:", [(c[0], c[1], c[4]) for c in cards])
        link = sa.locator("a.data_svc_card:visible", has_text=re.compile(r"^\s*신용카드(?!\s*\()"))
        with ctx.expect_page(timeout=20000) as np:
            link.first.click()
        sc = np.value
        try:
            sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
            ok = sc.locator("button#confirm:visible")
            if ok.count():
                ok.first.click(); sc.wait_for_timeout(800)
            slot = lambda t: sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text=re.compile(f"^{t}$"))).first
            info = {t: slot(t).inner_text().replace("\n", " ")[:80] for t in ("구분", "자료", "기간", "카드", "전표상태")}
            print("조건:", info)
            A.cc_prepare(sc, "매출", "1001")
            info2 = {t: slot(t).inner_text().replace("\n", " ")[:80] for t in ("구분", "자료", "기간", "카드", "전표상태")}
            print("조건 뒤:", info2)
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
            d = sc.evaluate("""()=>{const g=Grids.getActiveGrid(); if(!g) return null;
              const cols=g.getColumns().map(c=>({name:c.name, field:c.fieldName, head:(c.header&&c.header.text)||'', vis:c.visible, w:c.width}));
              const n=g.getItemCount(); const rows=[];
              for(let i=0;i<Math.min(n,3);i++){const v=g.getValues(i); const o={};
                for(const k in v){const x=v[k]; o[k]=(typeof x==='number' && Math.abs(x)>=1000)?'#'+String(Math.round(Math.abs(x))).length+'자리':x}
                rows.push(o)}
              return {id:g.container?g.container.id:'', n, cols, rows}}""")
            btns = [t.strip() for t in sc.locator("button:visible").all_inner_texts() if t.strip()]
            json.dump({"조건": info, "조건뒤": info2, "grid": d, "buttons": btns}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            print("줄 수", d and d["n"], "→", OUT)
        finally:
            sc.close()
    finally:
        sa.close()
