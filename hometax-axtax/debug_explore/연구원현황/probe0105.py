import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as rs
from wehago_payroll_check_axtax import CDP
rs.FIRM = "도화구조"
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa, new = rs.firm_tab(c, "humanresource")
    print("탭", "새로" if new else "기존", sa.url[:90])
    if not re.search(r"/SW[A-Z]{2}\d{4}\?", sa.url):
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSA0105").first.click(); sa.wait_for_timeout(6000)
    else:
        sa.evaluate("u => { location.href = u }", re.sub(r"/SW[A-Z]{2}\d{4}\?", "/SWSA0105?", sa.url)); sa.wait_for_timeout(6000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    print("URL", sa.url[:120])
    sa.screenshot(path=os.path.join(OUT, "swsa0105_open.png"))
    # 화면 글자(라벨·버튼)만: 짧은 글자들
    els = sa.evaluate("""() => [...document.querySelectorAll('button:not([disabled]), span.fakeinput, label, .tab, li, input')].filter(e => e.offsetParent)
        .map(e => e.tagName + '|' + (e.id||'') + '|' + (e.className||'').toString().slice(0,40) + '|' + (e.innerText||e.value||e.placeholder||'').trim().slice(0,30))""")
    open(os.path.join(OUT, "swsa0105_els.txt"), "w", encoding="utf-8").write("\n".join(els))
    print("요소", len(els))
