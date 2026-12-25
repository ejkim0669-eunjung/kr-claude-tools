# 읽기만: 거래처등록 목록 → 거래처등록_NNN.json   python -I trade_master.py 86,87
import sys, os, re, json, time
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_book_check_axtax as B, axtax_common as cm
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
import subprocess
o = subprocess.run(["powershell","-NoProfile","-c","Get-CimInstance Win32_Process -Filter \"name like 'python%'\" | % CommandLine"],capture_output=True,text=True,errors="replace").stdout
o = [l for l in o.splitlines() if ".py" in l and "server.py" not in l and "trade_master.py" not in l]
print("다른 작업", o, flush=True)
if any("scan.py" not in l for l in o): raise SystemExit("다른 위하고 작업 중 — 나중에")
if o: time.sleep(60)   # 다른 세션 읽기가 비켜 줄 시간
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]; home = cm.wehago_main(ctx)
    if cm.is_login(home): raise SystemExit("로그인 화면 — 사람이 로그인")
    for no, sfx, name, biz, f in B.entries(B.load_targets(B.parse_rows(sys.argv[1]))):
        with B.open_sa(ctx, home, biz, name, int(sfx[1:]) - 1 if sfx else None) as sa:
            norm = lambda t: re.sub(r"\(주\)|주식회사|[()㈜\s]", "", B.key(t))
            nm, h = norm(name), norm(sa.locator("body").inner_text()[:3000])
            if not any(nm[i:i+3] in h for i in range(max(1, len(nm)-2))): raise SystemExit("다른 회사")
            for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click(); sa.wait_for_timeout(500)
            sa.locator('a#menu_13').first.click(); sa.wait_for_timeout(1500)
            links = sa.evaluate("()=>[...document.querySelectorAll('a[id]')].filter(a=>/거래처/.test(a.innerText||a.textContent)).map(a=>[a.id,(a.textContent||'').trim().slice(0,30),!!a.offsetParent])")
            print(no, links, flush=True)
            hit = [l for l in links if re.fullmatch(r"(일반)?거래처\s*등록", l[1])]
            if len(hit) != 1: print("메뉴 하나로 못 정함", [m for m in sa.evaluate("()=>[...document.querySelectorAll('a[id^=menu_]')].map(a=>[a.id,a.textContent.trim().slice(0,20)])")]); continue
            sa.evaluate("id=>{location.hash=location.hash.replace(/S[A-Z]{3}\\d{4}/,id)}", hit[0][0]) if not hit[0][2] else sa.locator("a#"+hit[0][0]).first.click()
            sa.wait_for_timeout(7000)
            print(sa.url.split("#")[-1][:60], re.sub(r"\s+", " ", sa.locator("body").inner_text())[:300], flush=True)
            G = sa.evaluate("()=>{const g=window.Grids&&Grids.getActiveGrid&&Grids.getActiveGrid(); return g? g.getDataProvider().getJsonRows(0,-1):null}")
            print("줄", None if G is None else len(G), list((G or [{}])[0])[:60], flush=True)
            for r in G or []: r.pop("no_social", None); r.pop("no_acnum", None)   # 주민번호·계좌번호는 저장 안 함
            if G: json.dump(G, open(os.path.join(HERE, f"거래처등록_{no:03d}{sfx}.json"), "w", encoding="utf-8"), ensure_ascii=False)
