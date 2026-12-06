# 매입매출전표(SABK0103) 조사(읽기만): 회사 열고 메뉴로 옮겨 달별 조회 → 응답 열 이름, 유형별 줄 수, 품명=거래처명 여부. 이름·금액 안 찍음.
# 인자: 명단번호 시작월 끝월
import sys, re, json, calendar, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, m1, m2 = int(sys.argv[1]), int(sys.argv[2]), int(sys.argv[3])
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2])
    try:
        sa.wait_for_timeout(2000)
        promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
        if promo.count(): promo.first.click(); sa.wait_for_timeout(800)
        link = sa.locator("a#SABK0103")
        for i in range(1, 10):
            if link.filter(visible=True).count(): break
            mb = sa.locator(f"a#menu_{i}")
            if mb.count(): mb.first.click(); sa.wait_for_timeout(1200)
        link.filter(visible=True).first.click(); sa.wait_for_timeout(5000)
        c = sa.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$"))
        if c.count() == 1: c.first.click(); sa.wait_for_timeout(500)
        print("화면", "SABK0103" in sa.url, sa.url[-40:])
        print("기간칸들", sa.evaluate("()=>[...document.querySelectorAll('.fake_inputbox')].filter(e=>e.offsetParent).map(e=>e.innerText.replace(/\d/g,'9').slice(0,20))"))
        print("확인 버튼", [b.strip()[:15] for b in sa.locator("button:visible").all_inner_texts() if b.strip()][:15])
        sa.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\sabk.png")
        b = sa.locator("button:visible, a:visible, span:visible", has_text=re.compile(r"^\s*기간\s*$"))
        if b.count(): b.first.click(); sa.wait_for_timeout(1000)
        tot = collections.Counter(); goods = collections.Counter(); trades = collections.Counter()
        for mo in range(m1, m2 + 1):
            last = calendar.monthrange(2026, mo)[1]
            boxes = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^2026\.")))
            for i, md in ((0, f"{mo:02d}01"), (1, f"{mo:02d}{last}")):
                boxes.nth(i).click(); sa.keyboard.type(md, delay=60); sa.keyboard.press("Tab"); sa.wait_for_timeout(400)
            with sa.expect_response(lambda r: r.url.split("?")[0].endswith("/smarta/sabk0103/") and r.request.method == "GET", timeout=30000) as rr:
                sa.locator("button:visible", has_text="조회").first.click()
            rows = json.loads(rr.value.body())["resultData"]; sa.wait_for_timeout(2500)
            if rows and not tot:
                r0 = rows[0]
                print("열", {k: ("숫자" if re.fullmatch(r"-?[\d.]+", str(v)) else ("글" if v not in (None, "") else "빈")) + ("" if len(str(v)) > 4 or re.search(r"[가-힣]", str(v)) else ":" + str(v)) for k, v in r0.items()})
            for r in rows:
                ty = str(r.get("ty_mth2")); gd = str(r.get("nm_good") or "").strip(); nm = str(r.get("nm_trade") or "").strip()
                tot[(ty, "자동" if r.get("sq_sbguid") else "손입력", "품명빈칸" if not gd else ("품명=거래처" if gd == nm else "품명있음"), "거래처있음" if nm else "거래처빈칸")] += 1
                if ty in ("22", "62") and gd: goods[gd[:6]] += 1
                if ty in ("22", "62"): trades[str(r.get("cd_trade") or "")] += 1
            sa.wait_for_timeout(2500)
        for k in sorted(tot): print(k, tot[k])
        print('현과 품명 종류', len(goods), '최다 건수', goods.most_common(1)[0][1] if goods else 0, '| 현과 거래처코드 종류', len(trades), trades.most_common(3))
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
