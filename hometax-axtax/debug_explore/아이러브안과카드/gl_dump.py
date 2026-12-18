# 아이러브안과의원 2026 일반전표 읽기(읽기만) — 원장님·이사님 계정·거래처 찾기
import sys, os, json, collections, re
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    t = [x for x in c.pages if "SABK0102" in x.url and W.FIRM in x.locator("body").inner_text()[:500]]
    if len(t) != 1: sys.exit(f"메뉴 탭 {len(t)}개")
    W.firm_tab = lambda c, k: (t[0], False)
    sa = W.open_slip(c)
    rows = W.show_period(sa, "0101", "1231")
json.dump(rows, open(os.path.join(HERE, "일반전표_2026.json"), "w", encoding="utf-8"), ensure_ascii=False)
print("줄", len(rows)); print("칸", list(rows[0].keys())[:40] if rows else "-")
C = collections.Counter
hit = [r for r in rows if re.search("원장|이사", str(r.get("nm_trade", "")) + str(r.get("nm_remark", "")) + str(r.get("nm_acctit", "")))]
print("원장·이사 줄", len(hit))
print(C((r.get("cd_acctit"), r.get("nm_acctit"), r.get("cd_trade"), r.get("nm_trade")) for r in hit).most_common(20))
