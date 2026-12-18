import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8"); W.FIRM = "아이러브안과의원"
d, no = sys.argv[1].split(":")
with sync_playwright() as p:
    sa = W.open_slip(p.chromium.connect_over_cdp(W.CDP).contexts[0])
    for r in W.show_period(sa, d[4:], d[4:]):
        if str(r["no_acct"]) == no:
            print(r["ty_gubn"], r["cd_acctit"], r["nm_acctit"], r.get("cd_trade"), r.get("nm_trade"), r.get("nm_remark"), len(str(r.get("mn_bungae1") or r.get("mn_bungae2"))))
