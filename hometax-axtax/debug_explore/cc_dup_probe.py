# 카드·현금 화면 중복전표(ty_jungstat=4) 줄 조사(읽기만): 같은 날·같은 금액·같은 거래처 줄이 어디 있는지, 화면 찍기. 누르지 않음. 이름·금액 안 찍음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
keep = "keep" in sys.argv[4:]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\dup.png"
t = w.load_targets({row})[0]
mmdd = w.OPEN_DAY.get(row) or f"{w.START_MONTH[t[1]]:02d}01"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        w.cc_prepare(sc, side, mmdd)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(w.CC_ROWS) or []
        print("줄", len(rows), "상태", collections.Counter(r["st"] for r in rows))
        dup = [r for r in rows if r["st"] == "4"]
        for d in dup:
            v = sc.evaluate("i=>Grids.getActiveGrid().getValues(i)", d["i"])
            same = [r for r in rows if r is not d and r["nm"] == d["nm"] and abs(r["total"]) == abs(d["total"])]
            print(" 중복", d["da"][4:], "유형", d["mth"], "합계부호", "-" if d["total"] < 0 else "+", f"{len(str(abs(int(d['total']))))}자리",
                  "차변", d["chacd"], "대변", d["daecd"], "err", re.sub(r"\d", "9", str(v.get("err_msg") or ""))[:60],
                  "| 같은 거래처·같은 금액 줄:", [(r["da"][4:], r["st"], "-" if r["total"] < 0 else "+") for r in same])
        if dup:
            sc.evaluate("i=>{const g=Grids.getActiveGrid();g.setTopItem(Math.max(0,i-2));g.setCurrent({itemIndex:i})}", dup[0]["i"]); sc.wait_for_timeout(800)
        sc.screenshot(path=SHOT)
        if keep: sc.bring_to_front()
    finally:
        for x in ctx.pages if not keep else []:  # keep = 사람이 보도록 화면 열어 둠(사람이 닫음)
            if "smarta" in x.url: x.close()
