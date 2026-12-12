# 10/2 7번 전표(남도유통 738,000 지급) 중 미발행분 미지급금 줄(거래처 빈칸) → 선급금 + 남도유통. ★쓰기, 줄이 딱 하나일 때만. 2026-12-10
import sys
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
w.FIRM = "에이블투앤티포"
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    G = w.show_period(sa, "0101", "1210")
    L = [i for i, g in enumerate(G) if g.get("da_date") == 20261002 and str(g.get("no_acct")) == "7"]
    hit = [i for i in L if G[i].get("cd_acctit") == "25300" and amt(G[i]) == 360000 and not str(G[i].get("cd_trade") or "").strip()]
    if len(L) != 3 or len(hit) != 1:
        sys.exit(f"멈춤 — 전표 줄 {len(L)}개, 고칠 줄 {len(hit)}개")
    i = hit[0]
    w.edit(sa, i, "cd_acctit", "25300", "131")
    w.edit(sa, i, "cd_trade", "", "0000000294")
    sa.wait_for_timeout(1500)
    G = w.show_period(sa, "0101", "1210")
    L = [g for g in G if g.get("da_date") == 20261002 and str(g.get("no_acct")) == "7"]
    ok = len(L) == 3 and any(g["cd_acctit"] == "13100" and amt(g) == 360000 and str(g.get("cd_trade")).strip() == "0000000294" for g in L) \
        and sum(int(g.get("mn_bungae1") or 0) for g in L) == sum(int(g.get("mn_bungae2") or 0) for g in L)
    print("재조회", "같음" if ok else "★다름", [(g["nm_acctit"], g.get("nm_trade")) for g in L])
