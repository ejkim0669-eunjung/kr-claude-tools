# -*- coding: utf-8 -*-
"""조사: 도화구조 급여자료입력 11/25 (2.급여+상여) 조회 때 오는 응답을 모두 저장하고, 사원 목록에서 퇴사일 있는 사람 수·연말 표시만 출력(이름 안 씀)."""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "도화구조", "도화구조")
    if not sa:
        sys.exit(why)
    try:
        d, days = paydays(sa, 2026, 11)
        if d is None:
            sys.exit(days)
        i = [k for k, x in enumerate(days) if str(x.get("fg_pay")) == "2"]
        if len(i) != 1:
            sys.exit(f"급여+상여 줄 {len(i)}개")
        dpr = sa.evaluate("devicePixelRatio"); box = d.locator("canvas").first.bounding_box()
        sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (i[0] + 0.5)) / dpr); sa.wait_for_timeout(500)
        d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
        resp = []
        sa.on("response", lambda r: resp.append(r) if "smarta" in r.url and "swsa0101" in r.url.lower() else None)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(5000)
        print("조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:3])
        for r in resp:
            try:
                j = r.json()
            except Exception:
                continue
            name = r.url.split("?")[0].rstrip("/").split("/")[-1]
            json.dump(j, open(os.path.join(OUT, f"11월급여_{name}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            for k, v in (j.items() if isinstance(j, dict) else [("list", j)]):
                if isinstance(v, list) and v and isinstance(v[0], dict):
                    keys = list(v[0].keys())
                    ret = [f for f in keys if "ret" in f or "out" in f or "yrend" in f or "yn_" in f]
                    print(name, k, len(v), "관련키:", ret[:15])
        sa.screenshot(path=os.path.join(OUT, "11월급여_퇴사확인.png"))
    finally:
        sa.close()
