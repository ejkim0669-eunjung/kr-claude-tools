# 전송 단계 확인(실제 고침·전송): 고칠 칸 넣기 → 체크 → SendSlip → 확인 → 요청 기록 → 둘째 창 '닫기' → 재조회 상태
# 그대로면 다시 체크 → SendSlip → 확인 → 전표전송(Tab) → 완료 확인 → 재조회. 이름·금액 안 찍음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
since = f"2026{w.START_MONTH[t[1]]:02d}01"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        def grid_rows():
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
            return sc.evaluate(w.CC_ROWS) or []
        w.cc_prepare(sc, side, since[4:])
        rows = grid_rows()
        todo, edits = w.plan_cardcash(rows, item, side, since)
        keys = {r["key"] for r in todo}
        for key, col, val in edits:
            print("고침", col, "→", val, "결과", w.bank_cell(sc, key, col, val, grid="GRID_TOP")); sc.wait_for_timeout(500)
        st = lambda: collections.Counter(r["st"] for r in grid_rows() if r["key"] in keys)
        print("고친 뒤 상태", st(), "유형", [r["mth"] for r in grid_rows() if r["key"] in keys])
        def check_send():
            ok = [r["i"] for r in grid_rows() if r["key"] in keys and r["st"] == "1"]
            sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); ids.forEach(i=>g.checkRow(i,true,false,true))}", ok)
            print("체크", sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length"), "/", len(ok))
            sc.locator("button#SendSlip:visible").click()
            w.click_dialog(sc, r"^\s*확인\s*$")
        reqs = []
        sc.on("request", lambda r: r.method != "GET" and reqs.append(r.method + " " + re.sub(r"\?.*", "", r.url)[-50:]))
        check_send(); sc.wait_for_timeout(8000)
        print("① 확인 뒤 요청", reqs); reqs.clear()
        w.click_dialog(sc, r"^\s*닫기\s*$", must="전송 대상 전표상태")
        sc.wait_for_timeout(1500)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
        s1 = st(); print("② 닫기 뒤 상태", s1, "요청", reqs); reqs.clear()
        if s1.get("1"):
            check_send()
            w.click_dialog(sc, r"^\s*전표전송\(Tab\)\s*$", must="전송 대상 전표상태")
            print("③ 완료창", w.click_dialog(sc, r"^\s*확인\s*$", secs=60)[:80], "요청", reqs)
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
            print("④ 전표전송 뒤 상태", st())
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
