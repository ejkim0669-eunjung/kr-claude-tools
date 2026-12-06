# 중복전표 줄이 매입매출전표(SABK0103)에 이미 있는지 대조(읽기만). 이름·금액 안 찍음.
import sys, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w, wehago_good_fill_axtax as g
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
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
        dup = [r for r in sc.evaluate(w.CC_ROWS) or [] if r["st"] == "4"]
        sc.close()
        g.goto_screen(sa)
        months = sorted({int(d["da"][4:6]) for d in dup})
        for mo in months:
            rows = g.query(sa, mo)
            for d in [d for d in dup if int(d["da"][4:6]) == mo]:
                same = [r for r in rows if str(r.get("da_date") or r.get("da_sbook") or "")[-8:].endswith(d["da"][4:]) or True]
                amt = lambda r: {abs(float(r[f])) for f in r if f.startswith("mn_") and isinstance(r[f], (int, float))}
                if d is dup[0]: print("금액열", [f for f in rows[0] if f.startswith("mn_")])
                day = [r for r in rows if str(r.get("da_date"))[-4:] == d["da"][4:]]
                hit = [r for r in day if abs(d["total"]) in amt(r)]
                print("  그날 전표", len(day), "줄 / 같은 금액", len(hit), "/ 그중 거래처 이름 같음", sum(1 for r in hit if str(r.get("nm_trade") or "").strip() == d["nm"]),
                      "/ 거래처 이름 일부 같음", sum(1 for r in hit if d["nm"][:3] in str(r.get("nm_trade") or "")))
                print(" 중복", d["da"][4:], "→ 매입매출전표 같은 거래처·같은 합계:", len(hit), "줄",
                      [(str(r.get("ty_mth2")), "자동" if r.get("sq_sbguid") else "손입력",
                        [str(r.get(f))[-4:] for f in ("da_sbook", "da_date", "dd_sbook") if r.get(f)]) for r in hit],
                      "| 응답 날짜열", [k for k in rows[0].keys() if "da" in k][:8] if rows else [])
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
