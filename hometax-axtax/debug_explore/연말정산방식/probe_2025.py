# -*- coding: utf-8 -*-
"""읽기만(2026-12-22): 한 회사 SmartA 급여 → 인사연도 Y(기본 2025) → SWYM0112·SWYM0101·SWYM0105 열고 조회 → 응답 JSON·화면 글자·사진 저장 → 연도 되돌림.
사용: python -I probe_2025.py 명단번호 [연도]   (명단번호 = 김은정 담당거래처.xlsx 줄 순번)
누르는 것: 메뉴 링크·'조회' 버튼·탭(총괄/연말/중도)만. 사원불러오기·마감·저장 버튼은 누르지 않음. Esc 안 씀."""
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
from axtax_common import CDP, wehago_main
sys.path.insert(0, r"C:\hometax-axtax")
from wehago_yearend_work_axtax import open_pay

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ye_lib import hr_year, home
from wehago_yearend_check_axtax import LIST, close_popups

sys.stdout.reconfigure(encoding="utf-8")
k = int(sys.argv[1]); Y = int(sys.argv[2]) if len(sys.argv) > 2 else 2025
rows = list(openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True))
name = str(rows[k - 1][2] or "").strip(); biz = re.sub(r"\D", "", str(rows[k - 1][3] or ""))
if "플레이모도" in name: raise SystemExit("제외 거래처")
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), f"{k:03d}_{Y}")
os.makedirs(OUT, exist_ok=True)
got = []

def keep(r):
    if "/smarta/" not in r.url and "swym" not in r.url.lower(): return
    try: got.append((r.url, r.json()))
    except Exception: pass

def dump(tag, sa):
    sa.screenshot(path=os.path.join(OUT, f"{tag}.png"))
    open(os.path.join(OUT, f"{tag}.txt"), "w", encoding="utf-8").write(sa.locator("body").inner_text())
    json.dump([{"url": u, "json": j} for u, j in got], open(os.path.join(OUT, f"{tag}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(tag, "응답", len(got), [re.sub(r"\?.*", "", u).split("/smarta/")[-1][-60:] for u, _ in got][:15]); got.clear()

def go(sa, sid, label):
    if not sa.locator("a#menu_1:visible").count():
        sa.go_back(); sa.wait_for_timeout(2500)
    sa.locator("a#menu_1").click(); sa.wait_for_timeout(1500)
    sa.locator(f"a#{sid}.text_link:visible").first.click(); sa.wait_for_timeout(6000)
    print(sid, "창:", close_popups(sa))

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = wehago_main(c)
    sa, why = open_pay(c, main, biz)
    if not sa: raise SystemExit(why)
    if True:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        old = hr_year(sa, Y); print("연도", old, "→", Y)
        if old is None: raise SystemExit(f"{Y} 연도 없음")
        sa.on("response", keep)
        try:
          try:
            go(sa, "SWYM0112", "간소화"); dump("SWYM0112_열자마자", sa)
            q = sa.get_by_role("button", name="조회", exact=True)
            if q.count(): q.first.click(); sa.wait_for_timeout(5000); print("창:", close_popups(sa))
            dump("SWYM0112_조회", sa)
            go(sa, "SWYM0101", "원천징수영수증"); dump("SWYM0101_열자마자", sa)
            for tab in ("연말", "총괄", "중도"):
                t = sa.get_by_role("button", name=tab, exact=True)
                if t.count(): t.first.click(); sa.wait_for_timeout(3500); print("창:", close_popups(sa)); dump(f"SWYM0101_{tab}", sa)
            go(sa, "SWYM0105", "종전근무지"); dump("SWYM0105_열자마자", sa)
          except Exception as e:
            print("멈춤:", str(e).splitlines()[0][:200]); sa.screenshot(path=os.path.join(OUT, "멈춤.png"))
        finally:
            sa.remove_listener("response", keep)
            home(sa); hr_year(sa, int(old)); print("연도 되돌림", old); sa.close()
