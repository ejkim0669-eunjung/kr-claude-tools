# 사용자 시연(2026-12-06): 중복전표 줄 체크 → 일괄변경기능 → 거래처명을품명으로일괄변경 → 확인 → 전표전송(분개포함). 쓰기.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\dup_send_after.png"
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
        dup = [r for r in sc.evaluate(w.CC_ROWS) or [] if r["st"] == "4" and r["da"][4:] >= mmdd]
        keys = [r["key"] for r in dup]
        print("중복", len(dup), "체크", sc.evaluate(w.CHECK_KEYS, keys))
        if not dup: raise SystemExit("중복 줄 없음")
        b = sc.locator("button", has_text=re.compile(r"^\s*일괄변경기능\s*$")).filter(visible=True)
        b.first.click(timeout=8000); sc.wait_for_timeout(1200)
        sc.locator("span:visible", has_text=re.compile(r"^\s*거래처명을품명으로일괄변경\s*$")).first.click(timeout=8000); sc.wait_for_timeout(2000)
        print("창1", w.click_dialog(sc, r"^\s*확인\s*$", must="품명으로 일괄"))
        sc.wait_for_timeout(2500)
        more = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))
        if more.count() == 1:
            print("창2", w.click_dialog(sc, r"^\s*확인\s*$"))
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        now = {r["key"]: r for r in sc.evaluate(w.CC_ROWS) or []}
        print("확인 뒤 상태", collections.Counter(now[k]["st"] for k in keys if k in now))
        print("다시 체크", sc.evaluate(w.CHECK_KEYS, keys))
        res = w.send_checked(sc)
        print("전송", res if isinstance(res, str) else f"오류검증 {len(res)}줄 — 멈춤")
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(4000)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        now = {r["key"]: r for r in sc.evaluate(w.CC_ROWS) or []}
        print("재조회 상태", collections.Counter(now[k]["st"] for k in keys if k in now), "기간안 전체", collections.Counter(r["st"] for r in now.values() if r["da"][4:] >= mmdd))
        sc.screenshot(path=SHOT)
    except w.Fail as e:
        print("멈춤:", e); sc.screenshot(path=SHOT)
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
