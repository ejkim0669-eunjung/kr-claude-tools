# 통장 화면: 확정제외 버튼 찾기 + 같은 날 다른 계좌 이체(출금=입금 같은 금액) 후보 세기 (조회만, 아무것도 안 누름: 필터·조회·계좌 선택만).
# 계좌번호·금액·상호는 출력하지 않는다. 사용: python -I debug_explore\bank_transfer_probe.py 명단번호 [MMDD]
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1]); mmdd = sys.argv[2] if len(sys.argv) > 2 else "0101"
t = w.load_targets({row})[0]
M = lambda s: re.sub(r"\d", "9", str(s))[:60]
ALL = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
    r.push({d:String(v.da_sbook||''), st:String(v.ty_jungstat), dep:Number(v.deposit_amount)||0, wd:Number(v.withdraw_amount)||0,
            sang:String(v.nm_sang_acctit||'')})}
  return r}"""
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        if sc.locator(".WSC_LUXDraggableDialog:visible").count():
            print("안내 창 있음 — 멈춤"); raise SystemExit
        print("버튼 글씨", sorted(set(M(b.inner_text()).replace("\n", " ").strip() + "#" + (b.get_attribute("id") or "")
                                    for b in sc.locator("button:visible").all())))
        w.set_start(sc, mmdd)
        sel = sc.locator("select:visible").first
        with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
        sc.wait_for_timeout(2000)
        n = sel.locator("option").count(); print("계좌 수", n)
        acc = []
        for oi in range(n):
            if oi:
                with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                    sel.select_option(index=oi)
                sc.wait_for_timeout(2000)
            w.bank_filter(sc, "전체")
            rows = sc.evaluate(ALL) or []
            acc.append(rows)
            sts = {}
            for r in rows: sts[r["st"]] = sts.get(r["st"], 0) + 1
            print(f"계좌{oi + 1} 줄 {len(rows)} 상태별 {sts} 필터 {[M(b.inner_text()).replace(chr(10), ' ') for b in sc.locator('button.btn_filter:visible').all()]}")
            if oi == 0:
                w.bank_filter(sc, "제외")
                ex = sc.evaluate(ALL) or []
                print("  제외 필터 줄", len(ex), "상태값", sorted({r["st"] for r in ex}), "상대계정", sorted({r["sang"] for r in ex})[:5])
        # 같은 날, 한 계좌 출금 = 다른 계좌 입금 같은 금액
        pairs = 0
        for a, ra in enumerate(acc):
            for r in ra:
                if r["wd"] <= 0: continue
                for b, rb in enumerate(acc):
                    if b != a and any(x["d"] == r["d"] and x["dep"] == r["wd"] for x in rb):
                        pairs += 1; print(f"  후보: 계좌{a + 1} 출금(상태 {r['st']}, 상대 {r['sang']}) → 계좌{b + 1} 입금(상태 {[x['st'] + '/' + x['sang'] for x in rb if x['d'] == r['d'] and x['dep'] == r['wd']]}) 날짜 {r['d'][4:]}")
                        break
        print("이체 후보", pairs)
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
