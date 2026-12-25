"""본점 세무법인 역삼 자동전표 신용카드·현금영수증 매입·통장 화면을 새 탭으로 열어 1/1~ 전 줄 저장(읽기만, 탭은 열어 둠). → card.json cash.json bank.json"""
import sys, json, os, re, time, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_autoslip_send_axtax as au, wehago_yeoksam_ar_axtax as Y, wehago_research_salary_axtax as W
H = os.path.dirname(os.path.abspath(__file__)); t0 = time.time()
au.CC_STATES = set(au.CC_STATES) | {"삭제"}
_set0 = au.set_start; au.set_start = lambda s, m: _set0(s, "0701" if m == "0101" else m)   # 본점 회계기간 7/1~6/30
ALL = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; return [...Array(g.getItemCount()).keys()].map(i=>{
  const v=g.getValues(i), o={}; for(const k in v) if(v[k]!=null&&typeof v[k]!=='object'&&!/card|acnt|account/i.test(k)) o[k]=v[k];
  try{o._biz=String((g.getDisplayValues(i)||{}).ty_biz||'')}catch(e){} return o})}"""
def save(n, R):
    json.dump(R, open(os.path.join(H, n + ".json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    print(n, len(R), sorted(collections.Counter((str(r["da_sbook"])[:6], str(r["ty_jungstat"])) for r in R).items()), f"{time.time()-t0:.0f}초", flush=True)
if __name__ == "__main__":
  with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1 or au.is_login(main[0]): raise SystemExit("메인 탭·로그인 확인")
    main = main[0]; main.bring_to_front()
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호")); box.fill(W.biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
    from wehago_card_cash_match_axtax import pick_quick
    b = pick_quick(main, "회계", "본점")
    if b.count() != 1: raise SystemExit(f"본점 버튼 {b.count()}")
    with c.expect_page(timeout=60000) as np: b.first.click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if au.is_login(sa) or not Y.tab_title_ok(sa.title()): raise SystemExit("본점 아님 " + sa.title())
    for x in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): x.click()
    C = au.survey(sa); print(C)
    def op(k):
        sa.bring_to_front()
        with c.expect_page(timeout=20000) as np: sa.locator("a.data_svc_card").nth(k).click()
        s = np.value; s.wait_for_load_state("domcontentloaded"); s.wait_for_timeout(5000)
        if au.is_login(s) or not Y.tab_title_ok(s.title()): raise SystemExit("본점 화면 아님 " + s.title())
        return s
    for k, x in enumerate(C):
        if x[1] == "매입" and x[0] in ("신용카드(국세청)", "현금영수증"):
            s = op(k); n = "card" if "카드" in x[0] else "cash"
            try:
                au.cc_prepare(s, "매입", "0701"); s.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); s.wait_for_timeout(400); save(n, s.evaluate(ALL))
            except Exception as e: print(n, "멈춤", str(e)[:200])
            s.screenshot(path=os.path.join(H, n + ".png"))
        if x[0] == "통장":
            s = op(k); s.screenshot(path=os.path.join(H, "bank.png"))
            print("통장 창글", [au.mask(t) for t in s.locator("[class*=Dialog]:visible").all_inner_texts()][:3], s.locator("select:visible").all_inner_texts()[:3])
    print([(x.title(), x.url[30:70]) for x in c.pages if Y.tab_title_ok(x.title())])
