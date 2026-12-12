"""SWBU0119 급여현황 탭: 조회기간 FROM~TO(YYYYMM) 넣고 '조회'(읽기). 응답에서 키·줄 수만 출력, 합계는 파일로. 사람별 자료는 저장 안 함.
python -I step14_jumin_paytab_query.py 202512 202512"""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from dohwa_payroll_check_axtax import nav, FIRM
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
here = os.path.dirname(os.path.abspath(__file__)); fr, to = sys.argv[1], sys.argv[2]
SP = r"C:\Users\admin\AppData\Local\Temp\claude\s\505065858907\scratchpad"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main_pg = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main_pg, FIRM, FIRM)
    if not sa: raise SystemExit(why)
    try:
        nav(sa, "SWBU0119")
        sa.get_by_text("급여현황", exact=True).first.click(); sa.wait_for_timeout(3000)
        dates = sa.evaluate("""() => [...document.querySelectorAll('div.period_wrap span.fakeinput')].filter(e=>e.getBoundingClientRect().width>0).map(e=>{const b=e.getBoundingClientRect();return [b.left+b.width/2,b.top+b.height/2]})""")
        if len(dates) != 2: raise SystemExit(f"조회기간 칸 {len(dates)}개 — 멈춤")
        for (x, y), v in zip(dates, (fr, to)):
            sa.mouse.click(x, y); sa.wait_for_timeout(400); sa.keyboard.type(v); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
        shown = sa.evaluate("""() => [...document.querySelectorAll('div.period_wrap span.fakeinput')].filter(e=>e.getBoundingClientRect().width>0).map(e=>e.innerText.trim())""")
        print("조회기간 화면값", shown)
        if [x.replace(".", "").replace("-", "") for x in shown] != [fr, to]: raise SystemExit("조회기간이 안 들어감 — 멈춤")
        got = []
        sa.on("response", lambda r: got.append(r) if "swbu0119" in r.url.lower() else None)
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
        sa.screenshot(path=os.path.join(SP, f"급여현황_{fr}_{to}.png"))
        dl = [t[:150] for t in sa.locator("[class*=Dialog]:visible, [role=dialog]:visible").all_inner_texts()]
        print("창", dl)
        for r in got:
            j = r.json(); print(r.url.split("?")[0][-50:])
            for k, v in (j.items() if isinstance(j, dict) else [("list", j)]):
                if isinstance(v, list) and v and isinstance(v[0], dict):
                    print(" ", k, len(v), "키", sorted(v[0].keys()))
                    num = {kk: round(sum(float(x.get(kk) or 0) for x in v)) for kk in v[0] if all(str(x.get(kk) or 0).replace('.', '', 1).lstrip('-').isdigit() for x in v)}
                    json.dump(num, open(os.path.join(here, f"SWBU0119_급여현황_{fr}_{to}_{k}_합.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    finally:
        sa.close()
