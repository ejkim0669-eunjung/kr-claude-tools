# 아이러브안과의원 계정별원장(SABK0107) 세금과공과 817 — 2025·2026 줄 저장(읽기만), 2026-12-20
# ★기수는 바꾸지 않음: 2025 는 jungi_slip POST 본문 기간·gisu 만 route 로 바꿈(결산준비/ledger_mat.py body_for 복사)
import sys, os, re, json, calendar
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import wehago_main, is_login, CDP
sys.stdout.reconfigure(encoding="utf-8")
FIRM, BIZ = (sys.argv[2], sys.argv[3]) if len(sys.argv) > 3 else ("아이러브안과의원", "139-99-61707")   # 다른 회사: 코드 상호 번호
CODE = sys.argv[1] if len(sys.argv) > 1 else "817"   # 계정 코드 앞 3자리
HERE = os.path.dirname(os.path.abspath(__file__))
head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")


def body_for(b, y, m=12):
    cur = int(re.search(r"gisu=(\d+)", b).group(1)); cy = int(re.search(r"start_slip_date=(\d{4})", b).group(1))
    end = f"{y}{m:02d}{calendar.monthrange(y, m)[1]}"
    for k, v in (("start_slip_date", f"{y}0101"), ("end_slip_date", f"{y}1231"), ("from_search_date", f"{y}0101"),
                 ("to_search_date", end), ("gisu", str(cur - (cy - y))), ("ym_insa", str(y))):
        b, n = re.subn(rf"(?<![a-z_]){k}=[^&]*", f"{k}={v}", b)
        if n != 1: raise SystemExit(f"요청 본문에 {k} {n}개")
    return b


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    m = wehago_main(c)
    for x in m.locator("button.mainDialog2__close:visible").all(): x.click(); m.wait_for_timeout(800)   # 메인 광고 창이 버튼을 가림
    box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
    box.fill(""); m.wait_for_timeout(300); box.fill(FIRM); box.press("Enter"); m.wait_for_timeout(4000)
    b = m.locator("button.btn_quick:visible", has_text="회계")
    rowtxt = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
    hit = [i for i in range(b.count()) if re.match(rf"\s*(\[[^\]]*\]\s*)?{re.escape(FIRM)}\s+{BIZ}", b.nth(i).evaluate(rowtxt))]
    if len(hit) != 1: raise SystemExit(f"검색 결과 '{FIRM} {BIZ}' 줄 {len(hit)}개 — 멈춤")
    with c.expect_page(timeout=60000) as np: b.nth(hit[0]).click()
    s = np.value; s.wait_for_load_state("domcontentloaded"); s.wait_for_timeout(7000)
    opened = [s]
    try:
        if is_login(s) or FIRM not in head(s) or "(급여)" in head(s): raise SystemExit("SmartA 로그인 화면이거나 다른 회사 — 멈춤")
        bx = s.get_by_placeholder(re.compile("메뉴명을 입력")); bx.click(); bx.fill("계정별원장"); s.wait_for_timeout(1500)
        sug = s.locator("a:visible,li:visible", has_text=re.compile(r"^\s*계정별원장\s*$"))
        if not sug.count(): raise SystemExit("메뉴 검색에 '계정별원장' 없음")
        with c.expect_page(timeout=20000) as np2: sug.first.click()
        sa = np2.value; opened.append(sa); sa.wait_for_load_state("domcontentloaded")
        for _ in range(15):
            sa.wait_for_timeout(1000)
            if "/account/SABK0107" in sa.url and sa.locator("button:visible", has_text="조회").count(): break
        else: raise SystemExit("계정별원장 탭이 안 뜸")
        sa.wait_for_timeout(1500)
        for x in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): x.click()
        print("머리:", " ".join(head(sa).split())[:80])
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{CODE}\s*$")).locator("visible=true")
        if not cell.count():   # 목록 아래쪽 — 계정과목 칸에 코드 넣어 한 줄만(대광건화 ledger_check 방식)
            sa.mouse.click(600, 188); sa.wait_for_timeout(800)
            sa.keyboard.press("Control+A"); sa.keyboard.type(CODE); sa.keyboard.press("Enter"); sa.wait_for_timeout(1200)
            sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(4000)
        if not cell.count(): raise SystemExit(f"{CODE} 줄 못 찾음")
        out = {}
        for y in (2026, 2025):
            got = []; h = lambda r: got.append(r) if "jungi_slip" in r.url else None
            if y == 2025: sa.route(re.compile(r"sabk0107/jungi_slip"), lambda rt: rt.continue_(post_data=body_for(rt.request.post_data, 2025)))
            sa.on("response", h)
            try:
                sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(4500)   # 조회 때 한 줄이면 저절로 골라져 요청이 감
                if not got: cell.first.click(); sa.wait_for_timeout(4500)
            finally:
                sa.remove_listener("response", h)
                if y == 2025: sa.unroute(re.compile(r"sabk0107/jungi_slip"))
            if not got: raise SystemExit(f"{y} 응답 없음")
            rows = got[-1].json()
            ac = {str(r.get("cd_acctit")) for r in rows if r.get("cd_acctit")}
            ds = sorted(str(r.get("da_date_all") or "") for r in rows if r.get("da_date") and r.get("da_date_all"))
            assert ac <= {CODE + "00"}, f"{y} 응답 계정 {ac}"
            assert not ds or ds[0][:4] == ds[-1][:4] == str(y), f"{y} 날짜 {ds[:1]}~{ds[-1:]}"
            out[str(y)] = rows; print(y, "줄", len(rows), "날짜있는줄", len(ds))
        json.dump(out, open(os.path.join(HERE, f"원장_{CODE}.json" if FIRM == "아이러브안과의원" else f"원장_{CODE}_{FIRM}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    finally:
        for x in opened[::-1]:
            try: x.close()
            except Exception: pass
