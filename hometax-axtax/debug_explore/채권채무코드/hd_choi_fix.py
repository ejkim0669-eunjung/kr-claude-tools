# -*- coding: utf-8 -*-
"""한국대학봉사회: 적요 '213최연우' 미수금 차변 2줄(20261105-4, 20261206-2) 거래처 1012 김진영 → 1052 최연우 (★쓰기, 사용자 승인 2026-12-25)
인자 없음 = 줄만 확인(읽기), --apply = 바꾸고 재조회, 거래처 칸 말고는 안 바뀌었는지 대조"""
import sys, os, collections, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE); sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_book_check_axtax as B, wehago_research_salary_axtax as W, wehago_trade_code_axtax as T, deposit_fix as F
OLD, NEW = "0000001012", "0000001052"
WANT = {(20261105, 4), (20261206, 2)}
sig = lambda G: collections.Counter((r["da_date"], r["no_acct"], r["cd_acctit"], str(r.get("ty_gubn")), T.key(r.get("nm_remark")), T.amt(r)) for r in G if r.get("da_date"))
codes = lambda G: collections.Counter((r["da_date"], r["no_acct"], r["cd_acctit"], T.code10(r.get("cd_trade"))) for r in G if r.get("da_date"))
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]; home = cm.wehago_main(ctx)
    if cm.is_login(home): raise SystemExit("로그인 화면 — 사람이 로그인")
    (no, sfx, name, biz, f), = B.entries(B.load_targets(B.parse_rows("2")))
    if "한국대학봉사회" not in name: raise SystemExit("명단 2번이 한국대학봉사회가 아님")
    with B.open_sa(ctx, home, biz, name) as sa:
        if "한국대학봉사회" not in B.key(sa.locator("body").inner_text()[:3000]): raise SystemExit("다른 회사")
        close = lambda: [(b.click(), sa.wait_for_timeout(500)) for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all()]
        close(); sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SABK0102").filter(visible=True).first.click(timeout=10000); sa.wait_for_timeout(6000); close()
        G = W.show_period(sa, "0101", f"{datetime.date.today():%m%d}")
        L = [r for r in G if (int(r.get("da_date") or 0), int(r.get("no_acct") or 0)) in WANT and str(r["cd_acctit"]).startswith("120")
             and "최연우" in T.key(r.get("nm_remark")) and T.code10(r.get("cd_trade")) == OLD]
        for r in L: print(r["da_date"], r["no_acct"], r["cd_acctit"], r["ty_gubn"], r["nm_remark"], "지금", r["nm_trade"])
        names = {r["nm_trade"] for r in G if T.code10(r.get("cd_trade")) == NEW}
        print("1052 =", names)
        if len(L) != 2 or not names or not all("최연우" in str(n) for n in names): raise SystemExit("예상과 다름 — 안 씀")
        if "--apply" in sys.argv:
            G2 = F.apply_on(sa, G, [(r, "cd_trade", OLD, NEW, lambda g: T.code10(g.get("cd_trade")) == NEW) for r in L])
            print("전표 줄 그대로:", sig(G) == sig(G2), "| 코드 바뀐 줄:", dict(codes(G2) - codes(G)))
