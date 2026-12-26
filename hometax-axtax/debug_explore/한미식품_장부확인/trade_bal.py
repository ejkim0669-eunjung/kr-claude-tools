"""거래처원장(SABK0109) 잔액 탭 → trade_bal.json, 조회만. 같은 응답이 두 벌 저장되므로 [0] 만 쓴다."""
import sys,re,json; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
U="https://smarta.wehago.com/#/smarta/account?wehagoT&cNum=10531299&taxNum=1080625&taxAccounts=29&taxDate=2026010120261231&yn_private=0"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    m=[x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    mine=lambda:[x for x in c.pages if "10531299" in x.url]
    if mine(): raise SystemExit("이미 열림")
    m.evaluate("u=>{window.open(u)}",U)
    while not mine(): m.wait_for_timeout(200)
    sa,=mine()
    try:
        sa.get_by_text("일반전표입력",exact=True).first.wait_for(timeout=30000); sa.wait_for_timeout(1500)
        sa.get_by_text(re.compile("^주요장부")).first.evaluate("e=>e.click()"); sa.wait_for_timeout(1500)
        print(sa.evaluate("()=>[...document.querySelectorAll('a')].filter(a=>/^S[A-Z]{3}\\d{4}$/.test(a.id)&&!/새창/.test(a.innerText)).map(a=>a.id+a.innerText.trim())"))
        sa.locator("a",has_text=re.compile("^\\s*거래처원장\\s*$")).first.evaluate("e=>e.click()"); sa.wait_for_timeout(5000); sa.bring_to_front(); sa.screenshot(path=sys.argv[1]); print([b.inner_text() for b in sa.locator("button:visible").all()][12:60])
        L=[]; sa.on("response",lambda r:L.append(r) if "/smarta/sabk" in r.url else None)
        out={}
        for code in ("108","110","131","251","253","262","259"):
            lb=sa.locator("button:visible",has_text="조회").first.bounding_box(); t=sa.get_by_text("계정과목",exact=True).locator("visible=true").first.bounding_box()
            sa.mouse.click(t["x"]+t["width"]+40,t["y"]+t["height"]/2); sa.wait_for_timeout(500); sa.keyboard.press("Control+A"); sa.keyboard.type(code,delay=60); sa.wait_for_timeout(500); sa.keyboard.press("Enter"); ok=sa.get_by_text(re.compile(r"^확인\(enter\)$")).locator("visible=true").first; ok.wait_for(timeout=6000); sa.wait_for_timeout(700); ok.click(); sa.wait_for_timeout(900)
            L=[]; h=lambda r:L.append(r) if "/smarta/sabk0109" in r.url else None; sa.on("response",h)
            sa.locator("button:visible",has_text="조회").first.evaluate("e=>e.click()"); sa.wait_for_timeout(4000); sa.remove_listener("response",h)
            print(code,[ (r.url.split("?")[0][-35:],(r.request.post_data or r.url)[:300]) for r in L][:3], flush=True)
            for r in L:
                j=r.json(); 
                if isinstance(j,(list,dict)): out.setdefault(code,[]).append(j)
            json.dump(out,open("trade_bal.json","w",encoding="utf-8"),ensure_ascii=False)
            if not L or code=="108": sa.screenshot(path=sys.argv[1])
            if not L: break
    finally: sa.close()
