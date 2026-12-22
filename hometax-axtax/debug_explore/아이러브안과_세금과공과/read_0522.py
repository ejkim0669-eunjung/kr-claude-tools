# 2026-05-22 일반전표 읽기(읽기만) — 인출금 #8 확인, 2026-12-20
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    h = sa.evaluate("()=>document.body.innerText.slice(0,400)")
    if W.FIRM not in h or "(급여)" in h: raise W.Stop("다른 회사 탭")
    g = W.show_period(sa, "0522", "0522")
json.dump(g, open("일반전표_0522.json", "w", encoding="utf-8"), ensure_ascii=False, default=str)
amt = lambda r: int(str(r.get("mn_bungae1") or r.get("mn_bungae2") or 0).replace(",", "") or 0)
for r in g:
    if not r.get("no_acct"): continue
    print(r["no_acct"], {"1": "출금", "2": "입금", "3": "차변", "4": "대변"}.get(str(r["ty_gubn"]), r["ty_gubn"]), r["cd_acctit"], r.get("nm_acctit"), "|", r.get("nm_trade"), "|", r.get("nm_remark"),
          "| 자릿수", len(str(abs(amt(r)))), "| 입력", str(r.get("dt_insert"))[:16], "수정", str(r.get("dt_modify"))[:16], r.get("user_id") and "사용자ID있음")
