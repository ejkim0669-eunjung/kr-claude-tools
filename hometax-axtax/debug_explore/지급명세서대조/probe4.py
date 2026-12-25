# -*- coding: utf-8 -*-
"""읽기만: 퇴직소득원천징수영수증 1~12 조회 → 엑셀 퇴직 합계 줄과 어느 칸이 같은지 (값은 안 찍음). 사용: python -I probe4.py 시트번호"""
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
k = int(sys.argv[1])
roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or ""))) for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
ws = openpyxl.load_workbook(XLSX, data_only=True).worksheets[k - 1]
want = norm(ws.cell(3, 3).value); biz, _ = biz_of(ws, roster)
hd = [r for r in range(21, 60) if str(ws.cell(r, 2).value or "").strip() == "월"][0]
tot = [r for r in range(hd + 1, hd + 18) if str(ws.cell(r, 2).value or "").strip() == "합계"][0]
ex = {"인원": ws.cell(tot, 10).value, "금액": ws.cell(tot, 11).value, "소득세": ws.cell(tot, 12).value, "주민세": ws.cell(tot, 13).value}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa, why = P.open_company(c, main, biz, want, "SWRE0105")
    if not sa: raise SystemExit(why)
    sa._got = []
    sa.on("response", lambda r: sa._got.append(r) if "/smarta/" in r.url else None)
    try:
        sa.wait_for_timeout(2000)
        P.set_period(sa, 1, 12); sa.wait_for_timeout(1500)
        from wehago_paystmt_sheet_axtax import close_alerts
        close_alerts(sa)
        sa._got.clear(); P.button(sa, "조회").first.click(); sa.wait_for_timeout(4000); close_alerts(sa)
        j = next(r.json() for r in reversed(sa._got) if "/swre0105/main/" in r.url)
        json.dump(j, open(os.path.join(OUT, f"{k:02d}_SWRE0105.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        nums = dict(j["tot_data"][0])
        for row in j["grp_1"][:1]:
            print("줄 칸:", sorted(row.keys()))
        for g in j["grp_1"]:
            for a, v in g.items():
                if isinstance(v, (int, float)): nums["합_" + a] = nums.get("합_" + a, 0) + v
        nums["줄수"] = len(j["grp_1"])
        for name, v in ex.items():
            print(name, "엑셀값 있음" if v else "엑셀 빈칸", "→ 같은 칸:", [a for a, w in nums.items() if v and round(w or 0) == round(v)])
        sa.screenshot(path=os.path.join(OUT, f"{k:02d}_SWRE0105.png"))
    finally:
        sa.close()
