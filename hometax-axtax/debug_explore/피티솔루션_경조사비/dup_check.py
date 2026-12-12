# 읽기만: 입력표 46명 이름이 일반전표 적요에 이미 있는지(계정·날짜만 출력, 금액 안 씀)
import sys, os, openpyxl
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "피티솔루션"
r = [x for x in openpyxl.load_workbook(os.path.join(os.path.expanduser("~"), "Desktop", "피티솔루션_경조사비_입력표_20261211.xlsx"))["입력표"].iter_rows(min_row=2, values_only=True) if x[2] == "차변"]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c)
    G = W.show_period(sa, "0101", "1231")
    hit = 0
    for x in r:
        who = x[6].split()[1]
        f = [(str(g.get("da_date")), str(g.get("cd_acctit")), str(g.get("nm_remark"))) for g in G if who in str(g.get("nm_remark") or "")]
        if f: hit += 1
        print(x[1], x[6], "→", f or "없음")
    print("이미 적요에 이름 있는 건", hit, "/", len(r))
    ex = [(str(g.get("da_date")), str(g.get("nm_remark"))) for g in G if str(g.get("cd_acctit")) == "81300"]
    print("81300 줄 적요 전부:"); [print(" ", e) for e in ex]
    sa.close()
