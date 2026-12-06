# 카드·현금영수증 화면 구조 조사 (조회만). 이름·금액·카드번호 안 찍음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else ""
t = w.load_targets({row})[0]
M = lambda s: re.sub(r"\d", "9", re.sub(r"\s+", " ", str(s)))
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        print("주소", sc.url.split("#")[1][:40])
        print("열자마자 창", [M(d.inner_text())[:200] for d in sc.locator("div.WSC_LUXDialog, [class*=Dialog]").all() if d.is_visible() and d.inner_text().strip()][:3])
        print("기간", [M(x) for x in sc.locator("div.period_wrap").all_inner_texts()], "선택칸", [M(x)[:30] for x in sc.locator("div.LS_ngh_select2").all_inner_texts()])
        print("선택칸 이름", sc.evaluate("""()=>[...document.querySelectorAll('div.LS_ngh_select2')].filter(e=>e.offsetParent).map(e=>{let n=e.parentElement.parentElement;let lab=(n.innerText||"").replace(/리스트 열기/g,"").replace(/s+/g," ");return (lab||'?').trim().slice(0,12)+'='+e.innerText.replace(/리스트 열기/g,'').trim().slice(0,12)})"""))
        print("버튼id", sorted(set(b.get_attribute("id") or "" for b in sc.locator("button:visible").all())))
        print("버튼글", [M(b.inner_text())[:20] for b in sc.locator("button:visible").all() if b.inner_text().strip()][-25:])
        print("필터", [M(b.inner_text()) for b in sc.locator("button.btn_filter:visible").all()])
        print("그리드", [g.get_attribute("id") for g in sc.locator("div.realgrid_z").all()])
        w.set_start(sc, {"법인": "1001", "개인": "0701"}[t[1]])
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(4000)
        print("조회 뒤 창", [M(d.inner_text())[:200] for d in sc.locator("div.WSC_LUXDialog").all() if d.is_visible() and d.inner_text().strip()][:3])
        print("조회 뒤 버튼", [(b.get_attribute("id") or "")+":"+M(b.inner_text())[:16] for b in sc.locator("button:visible").all() if b.inner_text().strip()][-14:])
        for gid in ("GRID_TOP", "GRID_BOTTOM"):
            if not sc.locator(f"#{gid}:visible").count(): print(gid, "안보임"); continue
            sc.locator(f"#{gid}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
            info = sc.evaluate("""()=>{const g=Grids.getActiveGrid(); if(!g) return null;
              const cols=g.getColumns().filter(c=>c.visible).map(c=>c.name+'='+(c.header&&c.header.text||''));
              const n=g.getItemCount(); const st={};
              const keys=['ty_jungstat','ty_slip','yn_deduct','cd_acctit','nm_acctit','cd_sang_acctit','nm_sang_acctit','cd_trade','ty_deduct','ty_gubun','nm_good'];
              for(let i=0;i<n;i++){const v=g.getValues(i); const sig=keys.filter(k=>k in v).map(k=>k+':'+(['cd_trade','nm_good'].includes(k)?(String(v[k]||'').trim()?'있음':'없음'):String(v[k]))).join(' '); st[sig]=(st[sig]||0)+1}
              return {n, cols, st}}""")
            print(gid, "줄", info and info["n"]); print("  열", info and info["cols"])
            for k2, v2 in (info["st"].items() if info else []): print("   ", v2, k2[:200])
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
