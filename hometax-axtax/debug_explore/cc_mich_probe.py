# 카드·현금 화면 미추천(ty_jungstat=5) 줄 조사(읽기만): 열 값(한글·금액 가림)과 같은 거래처 확정 이력 유무, 화면 찍기. 누르지 않음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\mich.png"
t = w.load_targets({row})[0]
mmdd = w.OPEN_DAY.get(row) or f"{w.START_MONTH[t[1]]:02d}01"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        print("카드들", [w.parse_card(s)[:2] for s in el.all_inner_texts()])
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        w.cc_prepare(sc, side, mmdd)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(w.CC_ROWS) or []
        print("줄", len(rows), "상태", collections.Counter(r["st"] for r in rows), "기간안 상태", collections.Counter(r["st"] for r in rows if r["da"][4:] >= mmdd))
        done = [r for r in rows if r["st"] == "2"]
        print("확정 이력 대변", collections.Counter(r["daecd"] for r in done).most_common(4), "가능 대변", collections.Counter(r["daecd"] for r in rows if r["st"]=="1").most_common(3), "미추천 대변", collections.Counter(r["daecd"] for r in rows if r["st"]=="5").most_common(3))
        print("확정 이력 차변", collections.Counter(r["chacd"] for r in done).most_common(4), "유형", collections.Counter(r["mth"] for r in done).most_common(4))
        mi = [r for r in rows if r["st"] == "5"]
        for r in []:
            v = sc.evaluate("i=>Grids.getActiveGrid().getValues(i)", r["i"])
            empty = sorted(k for k, x in v.items() if x in (None, "") and not k.startswith("_"))
            print(" 미추천", r["da"][4:], "유형", r["mth"], "공제", r["gj"], "구분", repr(r["biz"]), "업종", repr(r["cate"][:8]), "차변", repr(r["chacd"]), "대변", repr(r["daecd"]),
                  "Code", "있음" if r["code"] else "빈칸", "품명", "있음" if r["remark"].strip() else "빈칸", "같은거래처 확정", sum(1 for d in done if d["nm"] == r["nm"]),
                  "합계", f"{len(str(abs(int(r['total']))))}자리", "빈 열", empty[:25])
        mi = [r for r in mi if r["da"][4:] >= mmdd]
        print("기간 안 미추천", len(mi))
        cc = sc.evaluate("""()=>{const g=Grids.getActiveGrid();const o={};for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
            const k=String(v.ty_jungstat)+'|'+Object.entries(v).filter(([f,x])=>/^0996/.test(String(x))||/card/i.test(f)).map(([f,x])=>f+'='+String(x).replace(/[0-9](?=[0-9]{4})/g,'*')).join(',');o[k]=(o[k]||0)+1}return o}""")
        for k, n in sorted(cc.items()): print(" 카드값", k[:200], n)
        if mi:
            sc.evaluate("i=>{const g=Grids.getActiveGrid();g.setTopItem(i);g.setCurrent({itemIndex:i})}", mi[0]["i"]); sc.wait_for_timeout(800)
        sc.screenshot(path=SHOT)
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
