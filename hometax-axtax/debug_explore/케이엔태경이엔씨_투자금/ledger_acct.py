# 계정별원장(SABK0107) 열린 탭에서 조회 → 왼쪽 계정 줄 클릭 → jungi_slip 응답 저장(읽기만) — 2026-12-10
# python -I ledger_acct.py 214 2026
import sys, os, json, re
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
code, tag = sys.argv[1], sys.argv[2]
got = []
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [pg for pg in c.pages if "/account/SABK0107" in pg.url]
    assert len(tabs) == 1, f"원장 탭 {len(tabs)}개"
    sa = tabs[0]; sa.bring_to_front()
    sa.on("response", lambda r: got.append(r) if "sabk0107/jungi_slip" in r.url else None)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
    cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
    assert cell.count() >= 1, f"{code} 줄 없음"
    got.clear()
    cell.first.click(); sa.wait_for_timeout(5000)
    sa.screenshot(path=os.path.join(HERE, f"원장_{code}_{tag}.png"))
    head = sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim()).join(' ')")
    rows = got[-1].json() if got else []
json.dump(rows, open(os.path.join(HERE, f"원장_{code}_{tag}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
print("머리", head, "응답", len(got), "줄", len(rows), "계정", sorted({str(r.get('cd_acctit')) for r in rows}))
