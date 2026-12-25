"""조사(읽기만): 검색 카드가 왜 걸러졌는지 — 글자는 가리고 꼬리표·번호 일치만."""
import sys,re; sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_payroll_ledger_axtax as pl, wehago_payroll_check_axtax as pc
T={t[0]:t for t in pc.load_targets(set())}
with sync_playwright() as p:
    m=pl.main_tab(p.chromium.connect_over_cdp(pc.CDP).contexts[0])
    for i in map(int,sys.argv[1:]):
        b=m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호")); b.fill(T[i][2]); b.press("Enter"); m.wait_for_timeout(3000)
        for c in m.locator("div.divtbl_bx:visible").all():
            t=re.sub(r"\s+"," ",c.inner_text()); n=re.search(r"\d{3}-\d{2}-\d{5}",t)
            print(i,"번호같음",bool(n) and re.sub(r"\D","",n[0])==T[i][2],"XXX",t.lstrip().startswith("[XXX]"),"사용안함","사용안함" in t,"급여버튼",c.locator("button.btn_quick",has_text="급여").count(),"원천신고","원천신고" in t)
