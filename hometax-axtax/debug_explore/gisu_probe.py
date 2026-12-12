# 회사 회계기수 조사(읽기만): 머리 기수·기간 버튼 글, 기수 버튼을 눌러 뜨는 목록 읽기(고르지 않음), 찍기. 전자세금계산서 화면 기간 칸 글.
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1])
SHOT = rf"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\gisu_{row}.png"
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2], row)
    try:
        cards = w.survey(sa)
        print("명단", row, t[1], "시작 MMDD", w.OPEN_DAY.get(row) or f"{w.START_MONTH[t[1]]:02d}01")
        hb = sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim())")
        print("머리 기수·기간", hb)
        print("카드", [(c[0], c[1], c[2], c[3], c[4]) for c in cards if c[4]])
        sa.screenshot(path=SHOT)
        b = sa.locator("button:visible", has_text=re.compile(r"^\s*\d+기\s*$"))
        if b.count() == 1:
            before = set(sa.evaluate("()=>[...document.querySelectorAll('li,a,span,div')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()).map(e=>e.innerText.trim())"))
            b.first.click(); sa.wait_for_timeout(1500)
            after = sa.evaluate("()=>[...document.querySelectorAll('li,a,span,div,td')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()).map(e=>e.innerText.trim())")
            print("기수 누른 뒤 새 글", [a for a in after if a not in before][:30])
            sa.screenshot(path=SHOT.replace(".png", "_list.png"))
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
