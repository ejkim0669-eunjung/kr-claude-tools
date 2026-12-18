import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
S = 1.25
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url and "yminsa=2025" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r))
    sa.mouse.click(84, 658); sa.wait_for_timeout(4000)
    for r in got:
        if "swsa0105/detail" in r.url:
            d = r.json()
            import re; print(re.findall(r"cd_emp=\w+", r.request.post_data or ""))
            open(OUT + r"\e2025.json", "w", encoding="utf-8").write(json.dumps(d, ensure_ascii=False))
            for x in d["grp1"]:
                if x.get("total") and x["idx"] == "1": print(x["nm_code"], {k: x[k] for k in x if k.startswith("mon_") and x[k]})
            for x in d["grp2"][:1]: print(x["title"], {k: x[k] for k in x if k.startswith("mon_") and x[k]})
