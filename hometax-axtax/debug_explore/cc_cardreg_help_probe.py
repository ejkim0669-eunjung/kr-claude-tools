# 카드 등록 창 빈 줄의 카드거래처 Code 칸에서 코드도움(F2) 목록 읽기만. 고르지 않고 '취소/닫기'로 닫음. Esc 안 씀. 숫자 가림.
# 사용: python -I debug_explore\cc_cardreg_help_probe.py 명단번호
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1])
SHOT = rf"C:\Users\admin\AppData\Local\Temp\claude\s\679629053878\scratchpad\cardhelp_{row}.png"
m9 = lambda s: re.sub(r"\d", "9", str(s))
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == ("신용카드(국세청)", "매입")][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(8000)
        if sc.locator("text=매입 신용카드 안내").count():
            sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(3000)
        info = sc.evaluate("""()=>{const g=Grids.getActiveGrid();const n=g.getItemCount();
            const b=[...Array(n).keys()].filter(i=>!g.getValues(i).cd_trade1);
            const v=b.length?g.getValues(b[0]):null; return {n,b, card:v&&v.no_ftnumber}}""")
        print("빈 줄", [i + 1 for i in info["b"]])
        if len(info["b"]) != 1:
            raise SystemExit("빈 줄이 하나가 아님 — 멈춤")
        i = info["b"][0]
        sc.evaluate("i=>{const g=Grids.getActiveGrid();g.setTopItem(Math.max(0,i-3));g.setCurrent({itemIndex:i,column:'cd_trade1'})}", i)
        sc.wait_for_timeout(800); sc.keyboard.press("F2"); sc.wait_for_timeout(3000)
        last4 = re.sub(r"\D", "", str(info["card"] or ""))[-4:]
        sc.keyboard.type(last4); sc.wait_for_timeout(2500)  # 도움창이 열리면 '찾을 내용'에 커서가 있음  # Enter 안 누름(확인=고르기)
        sc.screenshot(path=SHOT); print("화면", SHOT)
        sc.locator("button:visible", has_text="취소(esc)").click(); sc.wait_for_timeout(1000); print("도움창 닫음")
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
