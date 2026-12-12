"""SWBU0119 '급여현황' 탭 눌러 오는 응답만 저장(읽기). 줄 클릭·버튼 없음. 숫자는 출력 안 함."""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from dohwa_payroll_check_axtax import nav, FIRM
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
here = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main_pg = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main_pg, FIRM, FIRM)
    if not sa: raise SystemExit(why)
    try:
        nav(sa, "SWBU0119")
        got = []
        sa.on("response", lambda r: got.append(r) if "swbu0119" in r.url.lower() else None)
        sa.get_by_text("급여현황", exact=True).first.click(); sa.wait_for_timeout(5000)
        sa.screenshot(path=os.path.join(r"C:\Users\admin\AppData\Local\Temp\claude\s\505065858907\scratchpad", "급여현황.png"))
        for i, r in enumerate(got):
            try: j = r.json()
            except Exception: continue
            json.dump(j, open(os.path.join(here, f"SWBU0119_급여현황_{i}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            print(r.url.split("?")[0][-60:], {k: (len(v) if isinstance(v, list) else type(v).__name__) for k, v in (j.items() if isinstance(j, dict) else [("list", j)])})
            rows = next((v for v in (j.values() if isinstance(j, dict) else [j]) if isinstance(v, list) and v and isinstance(v[0], dict)), [])
            if rows: print("  키", sorted(rows[0].keys())[:40]); print("  ym", [x.get("ym_report") or x.get("ym") or x.get("yyyymm") for x in rows][:30])
    finally:
        sa.close()
