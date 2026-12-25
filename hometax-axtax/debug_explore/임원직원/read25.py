"""읽기만: 2025 일반전표 — 기수 버튼 안 누르고 sabk0102 GET 의 날짜·기수만 route 로 바꿔 응답을 받음. 이 탭에서는 아무것도 고치지 않고 닫는다."""
import sys,json,re;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM=sys.argv[1]; D=r"C:\hometax-axtax\debug_explore\임원직원"
def rt(route):
    r=route.request; u=r.url
    if r.method=="GET" and "start_date=2026" in u:
        g=int(re.search(r"gisu=(\d+)",u).group(1))
        for a,b in (("start_date=2026","start_date=2025"),("end_date=2026","end_date=2025"),("acc_begin=2026","acc_begin=2025"),("ym_insa=2026","ym_insa=2025"),(f"gisu={g}&",f"gisu={g-1}&")): u=u.replace(a,b)
        route.continue_(url=u)
    elif r.method=="GET": route.continue_()
    else: print('막음',r.method); route.abort()
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(W.CDP).contexts[0]; sa=W.open_slip(c)
    try:
        W.show_period(sa,"0101","1231"); got=[]   # 올해로 정상 조회한 뒤, 다시 누르는 조회만 2025 로
        sa.route(re.compile(r"smarta/sabk0102/\?"),rt)
        sa.on("response",lambda r: got.append(r) if "smarta/sabk0102/?" in r.url and r.request.method=="GET" else None)
        sa.get_by_role("button",name="조회",exact=True).locator("visible=true").last.click()
        for _ in range(40):
            sa.wait_for_timeout(500)
            if got: break
        sa.wait_for_timeout(3000); print("응답",len(got),[r.status for r in got])
        best=[]; n=-1
        while len(best)!=n or not n: n=len(best); sa.wait_for_timeout(2500); best=sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    finally: sa.close()
G=best; ds=sorted(str(g.get("da_date")) for g in G if g.get("da_date")); print(W.FIRM,len(G),ds[:1],ds[-1:]); assert ds and ds[0][:4]==ds[-1][:4]=="2025"
json.dump(G,open(D+rf"\{W.FIRM}_2025.json","w",encoding="utf-8"),ensure_ascii=False)
keys={(g["da_date"],g["no_acct"]) for g in G if str(g.get("cd_acctit"))[:3] in("801","802","803") and int(g.get("mn_bungae1") or 0)}
for k in sorted(keys):
    S=[g for g in G if (g["da_date"],g["no_acct"])==k]
    print(k,[(g["cd_acctit"],g["nm_acctit"],int(g.get("mn_bungae1") or 0),g.get("nm_trade"),g.get("nm_remark")) for g in S if str(g["ty_gubn"])=="3"],"대변",[(g["cd_acctit"],int(g.get("mn_bungae2") or 0)) for g in S if str(g["ty_gubn"])=="4"][:3])
