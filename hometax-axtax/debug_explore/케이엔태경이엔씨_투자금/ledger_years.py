# 기수를 바꿔 계정별원장(인자 계정)을 연도별로 저장(읽기만), 끝나면 올해 기수로 — 2026-12-10
import sys, os, subprocess, datetime
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, wehago_invest_check_axtax as I
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
def to_ledger(c):
    sa, _ = W.firm_tab(c, "account")
    sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0107' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
    return sa
ACCT = sys.argv[1]   # python -I ledger_years.py 계정 연도...
for y in sys.argv[2:]:
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        I.set_year(c, int(y)); sa = to_ledger(c)
        print(y, "hash", sa.evaluate("location.hash")[:40])
    r = subprocess.run([sys.executable, "-I", os.path.join(HERE, "ledger_acct.py"), ACCT, y], capture_output=True, text=True, encoding="utf-8")
    print(r.stdout.strip()[-300:], r.stderr.strip()[-300:])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    I.set_year(c, datetime.date.today().year); to_ledger(c)
    print("올해 기수로 돌림")
