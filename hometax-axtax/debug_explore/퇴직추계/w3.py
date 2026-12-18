import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url and "yminsa=2026" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    msg = sa.get_by_text("기존데이터를 불러오시겠습니까", exact=False).filter(visible=True)
    if msg.count() != 1: raise SystemExit("확인창 없음")
    got = []
    sa.on("response", lambda r: got.append(r) if "swre0104" in r.url.lower() else None)
    ok = sa.get_by_role("button", name="확인", exact=True).filter(visible=True)
    print("확인 버튼", ok.count())
    if ok.count() != 1: raise SystemExit("확인 버튼 1개 아님")
    ok.first.click(); sa.wait_for_timeout(5000)
    sa.screenshot(path=OUT + r"\아이러브안과_퇴직급여추계액_2026-12_수정후.png")
    for r in got:
        try: j = r.json()
        except Exception: continue
        def rows(o):
            if isinstance(o, list) and o and isinstance(o[0], dict): return o
            if isinstance(o, dict):
                for v in o.values():
                    x = rows(v)
                    if x: return x
            return []
        rs = rows(j)
        for x in rs:
            if str(x.get("cd_emp")) == "103": print({k: x.get(k) for k in ("am_paysum", "am_allowsum", "am_pay", "am_retireesti")})
        if rs: print("rows", len(rs), "합 자릿수", len(str(sum(int(float(x.get("am_retireesti") or 0)) for x in rs))), sum(int(float(x.get("am_retireesti") or 0)) for x in rs))
