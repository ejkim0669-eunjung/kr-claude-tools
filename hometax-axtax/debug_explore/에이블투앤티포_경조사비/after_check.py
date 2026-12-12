# 완료 알림 '확인' 클릭(키보드 안 씀) → 1/29~6/28 재조회 → 81300 줄·같은 전표 미지급금 줄 대조
import sys, os, json, openpyxl, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(os.path.expanduser("~"), "Desktop", "에이블투앤티포_경조사비_입력표_20261211.xlsx")
src = [r for r in openpyxl.load_workbook(SRC)["입력표"].iter_rows(min_row=2, values_only=True) if r[0]]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    for x in sa.locator("button").filter(visible=True).all():
        if x.inner_text().strip() == "확인": x.evaluate("e => e.click()"); sa.wait_for_timeout(1500); break
    rows = W.show_period(sa, "0101", "0630")
    json.dump(rows, open(os.path.join(D, "저장뒤_일반전표_0101_0630.json"), "w", encoding="utf-8"), ensure_ascii=False)
    keys = {(str(r["da_date"]), r["no_acct"]) for r in rows if str(r.get("cd_acctit")) == "81300" and str(r.get("nm_remark") or "")[:3] in ("조의금", "축의금")}
    mine = [r for r in rows if (str(r.get("da_date")), r.get("no_acct")) in keys]
    print("경조 전표", len(keys), "줄", len(mine))
    want = sorted((s[1].replace("-", ""), "3" if s[2] == "차변" else "4", s[3], s[6], s[6] if s[2] == "차변" else "이태희", s[5]) for s in src)
    have = sorted((str(r["da_date"]), str(r["ty_gubn"]), str(r["cd_acctit"]), r["nm_remark"], r["nm_trade"], int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)) for r in mine)
    print("입력표와", "같음" if have == want else "★다름")
    if have != want:
        for w in set(want) ^ set(have): print("  ", w)
    per = collections.Counter((str(r["da_date"]), r["no_acct"]) for r in mine)
    print("전표별 줄 수", sorted(per.values()))
    for k in keys:
        ls = [r for r in mine if (str(r["da_date"]), r["no_acct"]) == k]
        if sum(int(r.get("mn_bungae1") or 0) for r in ls) != sum(int(r.get("mn_bungae2") or 0) for r in ls): print("차대 다름", k)
