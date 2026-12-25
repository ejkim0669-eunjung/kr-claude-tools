import sys,json;sys.path.insert(0,r"C:\hometax-axtax");sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_wht_batch_axtax as B
D=r"C:\hometax-axtax\debug_explore\아리씨엠기타"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(B.H.CDP).contexts[0]; m=B.H.wehago_main(c)
    sa,why=B.P.open_company(c,m,"1798603398","아리씨엠","SWTA0101")
    if not sa: sys.exit(why)
    try:
        j,s=B.H.query(sa,1,6,"확인"); sa.screenshot(path=D+r"\상반기신고서.png")
    finally: sa.close()
json.dump(j,open(D+r"\상반기신고서.json","w",encoding="utf-8"),ensure_ascii=False)
h=j["header"]; print("저장본 창",s,{k:h.get(k) for k in("yn_close","fg_mmpart","ym_rvrsfrom","ym_rvrsto","ym_payfrom","ym_payto","dt_supply","fg_report","cnt_chasu1")})
for r in j["grp1"]:
    v={k:x for k,x in r.items() if isinstance(x,(int,float)) and x}
    if v: print(r["cd_srctax"],r.get("header2"),v)
print("손조정",B.manual_adjust(j))
