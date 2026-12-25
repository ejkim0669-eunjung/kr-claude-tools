"""본점 SAAC0103 전자세금계산서(매출) 다시 조회 → saac0103.json (읽기만)."""
import sys, json, os, collections, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_autoslip_send_axtax as au
H = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "SAAC0103" in x.url and x.title().endswith(" - 세무법인 역삼")]
    print([x.title() for x in c.pages if "smarta" in x.url])
    if len(T) != 1 or au.is_login(T[0]): raise SystemExit("탭·로그인 확인")
    sc = T[0]; sc.bring_to_front(); sc.screenshot(path=os.path.join(H, "read12_before.png"))
    print(au.query(sc, au.SIMPLE["전자세금계산서"]))
    R = sc.evaluate("()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++)r.push(g.getValues(i));return r}")
    sc.screenshot(path=os.path.join(H, "read12.png"))
    C = collections.Counter
    print(len(R), C((r["ty_jungstat"], r["da_sbook"]) for r in R))
    json.dump(R, open(os.path.join(H, "saac0103.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
