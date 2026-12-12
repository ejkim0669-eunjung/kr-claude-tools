# SmartA 회계 탭 메뉴 a#ID 와 글자 목록(읽기만) — 부가세 신고서 화면 ID 찾기 2026-12-10
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account")
    m = sa.evaluate("() => [...document.querySelectorAll('a[id]')].map(a => [a.id, (a.textContent||'').trim().slice(0,30)]).filter(x => /^SA[A-Z]{2}\\d{4}$/.test(x[0]) || /^menu_/.test(x[0]))")
    for x in m:
        if any(k in x[1] for k in ("부가", "신고", "합계표", "세금")) or x[0].startswith("menu_"):
            print(x)
    print("전체", len(m))
