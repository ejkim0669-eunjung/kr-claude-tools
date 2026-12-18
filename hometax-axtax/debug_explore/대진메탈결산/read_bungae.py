# -*- coding: utf-8 -*-
"""읽기만: 2026 대진메탈 분개장(SABK0113) 기본 기간 조회 → bungae_2026.json (화면지도 33)"""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    hdr = lambda x: " ".join(x.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))
    t = [x for x in real.pages if re.search(r"/account/SAB", x.url) and "대진메탈" in x.locator("body").inner_text()[:3000] and "2026.01.01" in hdr(x)]
    if not t: raise SystemExit("2026 대진메탈 SAB 탭 없음")
    sa = t[-1]; got = []
    sa.on("response", lambda r: got.append(r) if "sabk0113" in r.url else None)
    sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SABK0113')}"); sa.wait_for_timeout(8000)
    if "SABK0113" not in sa.url: raise SystemExit("분개장으로 못 옮김")
    with sa.expect_response(lambda r: "sabk0113/" in r.url and r.request.method == "GET", timeout=90000) as ri:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    d = ri.value.json(); rows = d["resultData"]["data"] if isinstance(d, dict) and "resultData" in d else d
    print("줄", len(rows))
    json.dump(rows, open(os.path.join(HERE, "bungae_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
