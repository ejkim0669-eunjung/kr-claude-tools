# -*- coding: utf-8 -*-
"""읽기만: 퇴직소득원천징수영수증(SWRE0105)·연말정산 근로소득원천징수영수증(SWYM0101) 화면의 버튼·탭·응답 기록. 사용: python -I probe2.py 시트번호"""
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import XLSX, norm, biz_of
import wehago_paystmt_close_axtax as P

sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.dirname(os.path.abspath(__file__))
P.SCREENS["SWRE0105"] = ("menu_2", "퇴직소득원천징수영수증")
P.SCREENS["SWYM0101"] = ("menu_1", "연말정산 근로소득원천징수영수증")
k = int(sys.argv[1])
roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or ""))) for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
ws = openpyxl.load_workbook(XLSX, data_only=True, read_only=True).worksheets[k - 1]
want = norm(ws.cell(3, 3).value); biz, _ = biz_of(ws, roster)


def shape(x):
    if isinstance(x, dict): return {a: shape(b) for a, b in x.items()}
    if isinstance(x, list): return [shape(x[0])] if x else []
    return type(x).__name__


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa, why = P.open_company(c, main, biz, want, "SWRE0105")
    if not sa: raise SystemExit(why)
    sa._got = []
    sa.on("response", lambda r: sa._got.append(r) if "/smarta/" in r.url else None)
    info = {}
    try:
        for scr in ("SWRE0105", "SWYM0101"):
            if scr != "SWRE0105":
                sa._got.clear()
                why = P.go_screen(sa, scr, back=True)
                if why: print(scr, why); continue
            sa.wait_for_timeout(3000)
            if scr == "SWRE0105":
                from wehago_paystmt_sheet_axtax import alive_dialogs, close_alerts
                print("기간", P.set_period(sa, 1, 12)); sa.wait_for_timeout(2000)
                print("창1", [x.inner_text()[:80] for x in alive_dialogs(sa)]); print("닫기", close_alerts(sa))
                P.button(sa, "조회").first.click(); sa.wait_for_timeout(4000)
                print("창2", [x.inner_text()[:80] for x in alive_dialogs(sa)]); print("닫기", close_alerts(sa))
            else:
                print("창3", [x.inner_text()[:80] for x in alive_dialogs(sa)]); P.button(sa, "총괄").first.click(); sa.wait_for_timeout(4000)
            d = {"buttons": sorted({t.strip() for t in sa.locator("button:visible").all_inner_texts() if t.strip()}),
                 "tabs": sa.locator("[role=tab]:visible, li.tab:visible, .WSC_LUXTab:visible").all_inner_texts(),
                 "dates": sa.locator("span.fakeinput:visible").all_inner_texts(),
                 "top": [t for t in sa.locator("body *:visible").all_inner_texts()[:0]],
                 "icons": sa.locator("span.icon_datefield:visible").count(),
                 "resp": []}
            for r in sa._got:
                try: j = r.json()
                except Exception: continue
                d["resp"].append([r.request.method, r.url.split("?")[0][-60:], r.url.split("?")[1][:120] if "?" in r.url else "", shape(j)])
            sa.screenshot(path=os.path.join(OUT, f"{k:02d}_{scr}.png"))
            info[scr] = d
            print(scr, "버튼", d["buttons"][:40], "탭", d["tabs"], "기간", d["dates"], "달력", d["icons"])
        json.dump(info, open(os.path.join(OUT, f"{k:02d}_probe2.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    finally:
        sa.close()
