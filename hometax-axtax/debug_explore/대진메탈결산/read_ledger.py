# -*- coding: utf-8 -*-
"""읽기만: 대진메탈 계정별원장(SABK0107) 코드 argv[1:] (기본 208 206) → ledger_<code>.json. 대광건화 ledger_check.py 방식"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
codes = sys.argv[1:] or ["208", "206"]
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    hdr = lambda x: " ".join(x.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))
    cand = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and not re.search(r"SAAS|SAAC", x.url) and "대진메탈" in x.locator("body").inner_text()[:3000] and "2026.01.01" in hdr(x)]
    if not cand: raise SystemExit("2026 기수 대진메탈 탭 없음 (기수는 안 바꿈)")
    sa = cand[-1]
    sa.bring_to_front()
    if "SABK0107" not in sa.url:
        sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SABK0107')}"); sa.wait_for_timeout(8000)
    if "SABK0107" not in sa.url: raise SystemExit("원장으로 못 옮김 " + sa.url[:80])
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    got = []
    sa.on("response", lambda r: got.append(r) if "sabk0107/jungi_slip" in r.url else None)
    for code in codes:
        sa.evaluate("()=>[...document.querySelectorAll('._isDialog button')].filter(b=>b.offsetParent&&b.innerText.trim()==='확인').forEach(b=>b.click())"); sa.wait_for_timeout(500)
        sa.mouse.click(600, 188); sa.wait_for_timeout(800)
        sa.keyboard.press("Control+A"); sa.keyboard.type(code); sa.keyboard.press("Enter"); sa.wait_for_timeout(1200)
        got.clear()
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(4000)
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
        if not cell.count(): sa.screenshot(path=os.path.join(HERE, f"ledger_{code}.png")); raise SystemExit(f"{code} 줄 못 찾음")
        if not got: cell.first.click(); sa.wait_for_timeout(4000)
        if not got: raise SystemExit(f"{code} 응답 없음")
        print(code, re.sub(r"[?&]timestamp.*", "", got[-1].url)[-110:])
        json.dump(got[-1].json(), open(os.path.join(HERE, f"ledger_{code}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
