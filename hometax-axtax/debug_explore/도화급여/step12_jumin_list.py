"""위하고 SWBU0119(주민세 종업원분) 목록(left) 읽기만 — 월별 줄을 json 으로 저장. 쓰기 없음(줄 클릭 안 함)."""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from dohwa_payroll_check_axtax import nav, FIRM
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "SWBU0119_목록.json")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main_pg = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main_pg, FIRM, FIRM)
    if not sa:
        raise SystemExit(why)
    try:
        got = []
        h = lambda r: got.append(r) if "/swbu0119/tab1/" in r.url else None
        sa.on("response", h)
        nav(sa, "SWBU0119")
        sa.remove_listener("response", h)
        if not got:
            raise SystemExit("목록 응답 없음")
        j = got[-1].json()
        json.dump(j, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        left = j.get("left") or []
        print("줄", len(left), "키", sorted(left[0].keys()) if left else None)
        for x in left:
            print(x.get("ym_report"), x.get("dt_pay"), "총급여자리", len(str(int(float(x.get("total_allowance") or 0)))) if "total_allowance" in x else "-")
    finally:
        sa.close()
