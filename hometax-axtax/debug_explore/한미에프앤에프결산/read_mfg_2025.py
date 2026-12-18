# -*- coding: utf-8 -*-
"""읽기만: 새 SmartA 탭 → 제조원가명세서(SACL0107) 2026 기간 끝 12월 조회 → 응답(당기·전기 칸) → mfg_2025.json, 탭 닫음.
기수는 바꾸지 않음(기수 버튼이 잠겨 있을 때가 있음) — 전기 칸 = 2025년 1~12월. 사용자 탭은 건드리지 않음."""
import sys, os, re, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as c
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(c.CDP).contexts[0]
    src = [x for x in real.pages if "smarta.wehago.com/#/smarta/account" in x.url and "한미에프앤에프" in x.locator("body").inner_text()[:3000]]
    if not src: raise SystemExit("한미에프앤에프 회계 탭 없음")   # 주소만 빌림
    nt = real.new_page()
    try:
        nt.goto(src[0].url); nt.wait_for_timeout(9000)
        if c.is_login(nt): raise SystemExit("로그인 화면 — 멈춤")
        for b in nt.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        if "SACL0107" not in nt.url:
            if re.search(r"/account/[A-Z]{4}\d{4}", nt.url):
                nt.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SACL0107')}")
            else:
                nt.locator("a#menu_5").first.click(); nt.wait_for_timeout(1500); nt.locator("a#SACL0107.text_link").first.click()
            nt.wait_for_timeout(8000)
        for b in nt.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        print("화면", nt.title())
        ins = [(i.get_attribute("class") or "")[:30] + "=" + (i.input_value() or "") for i in nt.locator("input:visible").all()]
        print("입력칸", ins[:12])
        log = []
        nt.on("response", lambda r: log.append(r) if "api.wehago.com/smarta/sacl0107" in r.url else None)
        nt.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); nt.wait_for_timeout(8000)
        for r in log: print(r.request.method, r.status, re.sub(r"[?&]timestamp.*", "", r.url)[:200])
        ok = [r for r in log if r.request.method == "GET" and r.status == 200]
        if not ok: raise SystemExit("제조원가명세서 응답 없음")
        json.dump([{"url": r.url, "body": r.json()} for r in ok], open(os.path.join(HERE, "mfg_2025.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
        print("응답", len(ok), "개 저장")
    finally:
        nt.close()
