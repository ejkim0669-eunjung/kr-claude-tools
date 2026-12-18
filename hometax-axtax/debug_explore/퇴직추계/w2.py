import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url and "yminsa=2026" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r) if "swre0104" in r.url.lower() and r.request.method == "GET" else None)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    sa.screenshot(path=OUT + r"\아이러브안과_퇴직급여추계액_2026-12_수정후.png")
    for r in got:
        try: j = r.json()
        except Exception: continue
        rows = j if isinstance(j, list) else next((v for v in j.values() if isinstance(v, list)), [])
        for x in rows:
            if str(x.get("cd_emp")) == "103":
                print({k: x.get(k) for k in ("am_paysum", "am_allowsum", "am_pay", "am_retireesti")})
        if rows: print("rows", len(rows), "합", sum(int(x.get("am_retireesti") or 0) for x in rows))
