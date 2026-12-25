"""읽기만: 회사 2026 일반전표 전체 저장 + 조회 요청 모양(값 가림) 보기."""
import sys,json;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM=sys.argv[1]; D=r"C:\hometax-axtax\debug_explore\임원직원"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(W.CDP).contexts[0]; sa=W.open_slip(c)
    try:
        log=[]; sa.on("request",lambda r: log.append((r.method,r.url.split("?")[0][-50:],r.url.split("?")[-1][:500],(r.post_data or "")[:900])) if "sabk0102" in r.url.lower() else None)
        G=W.show_period(sa,"0101","1231"); n=-1
        while len(G)!=n: n=len(G); sa.wait_for_timeout(3000); G=sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
        json.dump(G,open(D+rf"\{W.FIRM}_2026.json","w",encoding="utf-8"),ensure_ascii=False); print(W.FIRM,len(G))
        print("머리",sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))
        for x in log[-6:]: print(x)
    finally: sa.close()
keys={(g["da_date"],g["no_acct"]) for g in G if str(g.get("cd_acctit"))[:3] in("801","802","803") and int(g.get("mn_bungae1") or 0)}
for k in sorted(keys):
    print(k,[(g["ty_gubn"],g["cd_acctit"],g["nm_acctit"],int(g.get("mn_bungae1") or 0) or -int(g.get("mn_bungae2") or 0),g.get("nm_trade"),g.get("nm_remark")) for g in G if (g["da_date"],g["no_acct"])==k and g["ty_gubn"]=="3"])
