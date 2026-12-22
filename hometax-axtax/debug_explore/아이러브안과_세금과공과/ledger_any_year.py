# 계정별원장 다른 해 읽기(읽기만, 기수 안 바꿈) — 조회(acctit_list)·jungi_slip 요청 본문 둘 다 route 로 그 해로, 2026-12-20
# python -I ledger_any_year.py 해 코드3자리 상호 사업자번호   → 원장_<코드>_<상호>_<해>.json
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from playwright.sync_api import sync_playwright
from axtax_common import wehago_main, is_login, CDP
sys.stdout.reconfigure(encoding="utf-8")
Y, CODE, FIRM, BIZ = int(sys.argv[1]), sys.argv[2], sys.argv[3], sys.argv[4]
HERE = os.path.dirname(os.path.abspath(__file__))
head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")
import calendar
def body_for(b, y, m=12):
    cur = int(re.search(r"gisu=(\d+)", b).group(1)); cy = int(re.search(r"start_slip_date=(\d{4})", b).group(1))
    for k, v in (("start_slip_date", f"{y}0101"), ("end_slip_date", f"{y}1231"), ("from_search_date", f"{y}0101"),
                 ("to_search_date", f"{y}1231"), ("gisu", str(cur - (cy - y))), ("ym_insa", str(y))):
        b = re.sub(rf"(?<![a-z_]){k}=[^&]*", f"{k}={v}", b)
    return b
def rt(route):
    b = route.request.post_data or ""
    route.continue_(post_data=body_for(b, Y)) if "gisu=" in b and "start_slip_date=" in b else route.continue_()
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    m = wehago_main(c)
    for x in m.locator("button.mainDialog2__close:visible").all(): x.click(); m.wait_for_timeout(800)
    box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호")); box.fill(""); m.wait_for_timeout(300); box.fill(FIRM); box.press("Enter"); m.wait_for_timeout(4000)
    b = m.locator("button.btn_quick:visible", has_text="회계")
    rowtxt = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
    hit = [i for i in range(b.count()) if re.match(rf"\s*(\[[^\]]*\]\s*)?{re.escape(FIRM)}\s+{BIZ}", b.nth(i).evaluate(rowtxt))]
    if len(hit) != 1: raise SystemExit(f"'{FIRM} {BIZ}' 줄 {len(hit)}개")
    with c.expect_page(timeout=60000) as np: b.nth(hit[0]).click()
    s = np.value; s.wait_for_load_state("domcontentloaded"); s.wait_for_timeout(7000); opened = [s]
    try:
        if is_login(s) or FIRM not in head(s): raise SystemExit("로그인 화면이거나 다른 회사")
        bx = s.get_by_placeholder(re.compile("메뉴명을 입력")); bx.click(); bx.fill("계정별원장"); s.wait_for_timeout(1500)
        with c.expect_page(timeout=20000) as np2: s.locator("a:visible,li:visible", has_text=re.compile(r"^\s*계정별원장\s*$")).first.click()
        sa = np2.value; opened.append(sa); sa.wait_for_load_state("domcontentloaded")
        for _ in range(15):
            sa.wait_for_timeout(1000)
            if "/account/SABK0107" in sa.url and sa.locator("button:visible", has_text="조회").count(): break
        sa.wait_for_timeout(1500)
        for x in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): x.click()
        got = []; sa.on("response", lambda r: got.append(r) if "sabk0107" in r.url else None)
        sa.route(re.compile(r"sabk0107"), rt)
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{CODE}\s*$")).locator("visible=true")
        if not cell.count():   # 목록 아래쪽 — 계정과목 칸에 코드 넣고 다시 조회(대광건화 ledger_check 방식)
            sa.mouse.click(600, 188); sa.wait_for_timeout(800)
            sa.keyboard.press("Control+A"); sa.keyboard.type(CODE); sa.keyboard.press("Enter"); sa.wait_for_timeout(1200)
            got.clear(); sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(4500)
            sa.evaluate("()=>[...document.querySelectorAll('._isDialog button')].filter(b=>b.offsetParent&&b.innerText.trim()==='확인').forEach(b=>b.click())")
        if not cell.count():
            codes = sa.evaluate("()=>[...document.querySelectorAll('div,td,span')].filter(e=>e.offsetParent&&/^\\d{3}$/.test(e.innerText.trim())).map(e=>e.innerText.trim())")
            raise SystemExit(f"{Y} {CODE} 없음 — 목록 코드 {sorted(set(codes))}")
        if not [r for r in got if "jungi_slip" in r.url]:
            got.clear(); cell.first.click(); sa.wait_for_timeout(4500)
        js = [r for r in got if "jungi_slip" in r.url]
        if not js: raise SystemExit("응답 없음")
        rows = js[-1].json()
        ds = sorted(str(r.get("da_date_all") or "") for r in rows if r.get("da_date") and r.get("da_date_all"))
        assert not ds or ds[0][:4] == ds[-1][:4] == str(Y), (ds[:1], ds[-1:])
        json.dump(rows, open(os.path.join(HERE, f"원장_{CODE}_{FIRM}_{Y}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
        print(Y, CODE, "줄", len(rows), "날짜있는줄", len(ds))
    finally:
        for x in opened[::-1]:
            try: x.close()
            except Exception: pass
