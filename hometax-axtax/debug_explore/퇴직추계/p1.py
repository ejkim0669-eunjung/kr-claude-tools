import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url and "yminsa=2026" in x.url][0]
    got = []
    sa.on("response", lambda r: got.append(r) if "api.wehago" in r.url else None)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(2500)
    sa.get_by_role("button", name="확인", exact=True).filter(visible=True).first.click(); sa.wait_for_timeout(5000)
    for r in got:
        try: t = r.text()
        except Exception: t = ""
        if "search" in r.url: import json; rs=json.loads(t); rs=[v for v in rs.values() if isinstance(v,list) and v and "am_retireesti" in v[0]][0]; print(sum(int(float(x["am_retireesti"] or 0)) for x in rs)==636422256)
