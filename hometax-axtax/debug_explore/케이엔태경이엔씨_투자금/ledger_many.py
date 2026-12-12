# 계정별원장(SABK0107) 2026 여러 계정 줄 저장(읽기만) — 2026-12-10. python -I ledger_many.py 516 612 ...
import sys, os, json, re
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
got, out = [], {}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [pg for pg in c.pages if "/account/SABK0107" in pg.url]
    assert len(tabs) == 1, f"원장 탭 {len(tabs)}개"
    sa = tabs[0]; sa.bring_to_front()
    head = sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText)).map(b=>b.innerText.trim()).join(' ')")
    assert "2026.01.01" in head, head
    sa.on("response", lambda r: got.append(r) if "sabk0107/jungi_slip" in r.url else None)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
    sa.mouse.move(320, 600); [sa.mouse.wheel(0, -2000) for _ in range(10)]; sa.wait_for_timeout(800)
    for code in sys.argv[1:]:
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
        if cell.count() == 0:
            sa.mouse.move(320, 600)
            for _ in range(15):
                if cell.count(): break
                sa.mouse.wheel(0, 300); sa.wait_for_timeout(500)
        if cell.count() == 0:
            print(code, "줄 못 찾음"); continue
        got.clear(); cell.first.click(); sa.wait_for_timeout(4000)
        rows = got[-1].json() if got else []
        accts = {str(r.get("cd_acctit")) for r in rows if r.get("cd_acctit")}
        print(code, "줄", len(rows), accts)
        out[code] = rows
        sa.wait_for_timeout(1500)
json.dump(out, open(os.path.join(HERE, f"원장_점검_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
