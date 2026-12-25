import sys,re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=20000)
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    print(pg.url)
    for fr in pg.frames:
        # 비밀번호 칸은 읽지 않는다
        r=fr.evaluate("()=>[...document.querySelectorAll('.w2window,[class*=w2popup],[role=dialog],#ML_window')].filter(e=>getComputedStyle(e).display!='none'&&e.getClientRects().length&&e.innerText.trim()).slice(0,3).map(e=>[e.id,e.innerText.slice(0,500)])")
        for x in r: print("창",fr.url[:80],[x[0],re.sub(r"\d[\d,]{4,}","#",x[1])])
    t=pg.evaluate("document.body.innerText"); i=t.find("서브메뉴"); print(re.sub(r"\d[\d,]{4,}","#",t[i:i+900]).replace("\n"," | ")); print(re.findall(r"총 건수 : *\d+",t),"로그아웃" in t)
