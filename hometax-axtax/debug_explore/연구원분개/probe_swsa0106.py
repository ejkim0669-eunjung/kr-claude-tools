# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 회계전표처리(SWSA0106) 근로소득 줄마다 상세(grp2·3·4) → json.
전표추가·계정 고치기 없음. 조회 버튼과 줄 이동(화살표)만."""
import sys, os, re, json
import openpyxl
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, ROOT)
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import norm, open_screen
from wehago_slip_add_axtax import query_tab, walk_details

sys.stdout.reconfigure(encoding="utf-8")
FIRM = "도화기술"
roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or "")))
          for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
hits = sorted({b for n, b in roster if n and FIRM in n and len(b) == 10})
if len(hits) != 1:
    raise SystemExit(f"명단에서 {FIRM} 사업자번호 {len(hits)}개 — 멈춤")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1:
        raise SystemExit(f"위하고 메인 탭 {len(mains)}개")
    tabs = [x for x in c.pages if x.url.startswith("https://smarta.wehago.com/") and FIRM in x.locator("body").inner_text()[:3000]]
    if len(tabs) == 1:   # 이미 열린 도화기술 SmartA 급여 탭 (열림이 20초 넘게 걸린 경우)
        sa = tabs[0]
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSA0106").first.click(); sa.wait_for_timeout(5000)
    else:
        sa, why = open_screen(c, mains[0], hits[0], FIRM, menu="SWSA0106")
        if not sa:
            raise SystemExit(f"안 열림: {why}")
    sa._seen = []
    sa.on("response", lambda x: sa._seen.append(x) if "/swsa0106/" in x.url else None)
    try:
        rows = query_tab(sa, "근로소득")
        det = walk_details(sa, rows, len(rows) - 1) if rows else []
        json.dump({"rows": rows, "det": det}, open(os.path.join(HERE, "swsa0106_근로.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        for r, d in zip(rows, det):
            print(r["ym_rvrs"], r["dt_pay"], r.get("fg_name"), "전표:", r.get("dt_isu") or "-")
            for x in d.get("grp4") or []:
                print("   ", {k: v for k, v in x.items() if not k.startswith("mn_") and not k.startswith("am")}, "| 금액칸", [k for k in x if k.startswith(("mn_", "am"))])
    finally:
        sa.close()
