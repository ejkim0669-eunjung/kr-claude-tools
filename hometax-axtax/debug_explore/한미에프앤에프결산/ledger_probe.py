# 읽기만: 한미 탭 하나를 SABK0107 로 옮기고 조회 → sabk0107 응답 목록
import sys, os, json, re; sys.stdout.reconfigure(encoding="utf-8")
HERE=os.path.dirname(os.path.abspath(__file__))
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa=[x for x in c.pages if "SABK0109" in x.url or "SABK0107" in x.url][0]; sa.bring_to_front()
    if "SABK0107" not in sa.url:
        sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SABK0107')}"); sa.wait_for_timeout(8000)
    got=[]; sa.on("response", lambda r: got.append(r) if "sabk0107" in r.url.lower() else None)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    hdr=sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText)).map(b=>b.innerText.trim()).join(' ')")
    print("기간버튼:",hdr)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    for r in got:
        try: j=r.json()
        except Exception: j=None
        print(re.sub(r"[?&]timestamp.*","",r.url)[-120:], type(j).__name__, len(j) if hasattr(j,'__len__') else '')
        if isinstance(j,list) and j: print("  키:",list(j[0].keys())[:25])
    sa.screenshot(path=os.path.join(HERE,"ledger_probe.png"))
    json.dump([r.json() for r in got if r.ok][:3], open(os.path.join(HERE,"ledger_probe.json"),"w",encoding="utf-8"), ensure_ascii=False, default=str)
