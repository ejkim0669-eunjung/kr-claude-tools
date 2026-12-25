import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8"); W.FIRM = "경상농산"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    print(sa.evaluate("()=>({w:innerWidth,h:innerHeight,d:devicePixelRatio,cv:[...document.querySelectorAll('canvas')].map(e=>{const b=e.getBoundingClientRect();return [e.parentElement.id,b.x|0,b.y|0,b.width|0,b.height|0]})})"))
    b = sa.evaluate("()=>[...document.querySelectorAll('canvas')].map(e=>{const b=e.getBoundingClientRect();return [b.x,b.y,b.width,b.height]}).filter(b=>b[2]>500&&b[3]>100).sort((a,b)=>a[1]-b[1]).pop()")
    sa.mouse.click(b[0]+b[2]*0.47, b[1]+45*b[3]/250); sa.wait_for_timeout(1500)
    rs = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
    print(b, len(rs), [{k: r.get(k) for k in ("no_acct","ty_gubn","cd_acctit","nm_acctit","nm_trade")} for r in rs[:3]])
