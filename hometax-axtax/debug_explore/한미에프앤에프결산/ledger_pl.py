# 읽기만: 한미에프앤에프 계정별원장(SABK0107) 2026 손익 계정(401~960) 줄 → ledger_pl_2026.json. 2026-12-17
import sys, os, json, re, time; sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
from playwright.sync_api import sync_playwright
t0 = time.time(); got, lst, out = [], [], {}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "/account/SABK0107" in x.url and "한미에프" in x.locator("body").inner_text()[:3000]]
    assert len(tabs) == 1, f"한미 원장 탭 {len(tabs)}개"
    sa = tabs[0]; sa.bring_to_front()
    sa.on("response", lambda r: (got if "jungi_slip" in r.url else lst if "acctit_list" in r.url else []).append(r))
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    accts = [(a["cd_acctit"], a["nm_acctit"], a["cnt"]) for a in lst[-1].json()["data"] if 401 <= int(a["cd_acctit"][:3]) <= 960]
    print("손익 계정", len(accts))
    for code, nm, cnt in accts:
        short = code[:3]
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{short}\s*$")).locator("visible=true")
        sa.mouse.move(250, 600)
        for _ in range(40):
            if cell.count(): break
            sa.mouse.wheel(0, 300); sa.wait_for_timeout(400)
        if not cell.count(): raise SystemExit(f"{code} {nm} 줄 못 찾음")
        got.clear(); cell.first.click(); sa.wait_for_timeout(3500)
        if not got: raise SystemExit(f"{code} 응답 없음")
        rows = got[-1].json()
        ac = {str(r.get("cd_acctit")) for r in rows if r.get("cd_acctit")}
        assert ac <= {code}, f"{code} 응답 계정 {ac}"
        out[code] = {"nm": nm, "cnt": cnt, "rows": rows}
        print(code, nm, "줄", len(rows), "목록건수", cnt)
        sa.wait_for_timeout(1500)
json.dump(out, open(os.path.join(HERE, "ledger_pl_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
print(f"[시간] {time.time()-t0:.0f}초")
