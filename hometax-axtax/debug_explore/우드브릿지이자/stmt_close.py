"""이자배당원천징수영수증(SWET0105) 마감 — 지급명세서 명단 엑셀에 없는 회사용. do_period 재사용.
python -I stmt_close.py 회사 12월줄수 [--apply]   (기본 = 미리보기). 예: stmt_close.py 우드브릿지인베스트먼트 2"""
import sys, os, datetime; sys.path.insert(0, r"C:\hometax-axtax")
from wehago_paystmt_close_axtax import *
sys.stdout.reconfigure(encoding="utf-8")
firm, n12, dry = sys.argv[1], int(sys.argv[2]), "--apply" not in sys.argv
out = os.path.join(r"C:\hometax-axtax\debug_explore\지급명세서마감", f"{'dry_' if dry else ''}{firm}_{datetime.datetime.now():%m%d_%H%M}"); os.makedirs(out, exist_ok=True)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]; assert len(main) == 1
    sa, why = open_company(c, main[0], firm, card_norm(firm), "SWET0105")
    if not sa: raise SystemExit(why)
    sa._got = []; sa.on("response", lambda r: sa._got.append(r) if "/smarta/" in r.url else None)
    try:
        rows = query_rows(sa, "SWET0105", 12, 12)
        print("12월 줄", len(rows), [card_norm(r.get("nm_krname")) for r in rows])
        if len(rows) != n12: raise SystemExit("12월 줄 수가 다름 — 멈춤")
        rows = query_rows(sa, "SWET0105", 1, 12)
        print("연간 줄", len(rows), [card_norm(r.get("nm_krname")) for r in rows], "마감", is_closed(sa))
        print(do_period(sa, "SWET0105", dry, print, lambda t: os.path.join(out, t + ".png")))
        if not dry:
            query_rows(sa, "SWET0105", 1, 12); print("다시 조회 마감:", is_closed(sa))
        sa.screenshot(path=os.path.join(out, "끝.png"))
    except Exception:
        sa.screenshot(path=os.path.join(out, "멈춤.png")); raise
    finally: sa.close()
print(out)
