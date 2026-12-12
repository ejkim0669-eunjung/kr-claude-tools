# -*- coding: utf-8 -*-
"""열려 있는 SWTA0101(도화구조)에서 귀속·지급 기간을 모두 M월로 맞추고 조회. 응답 json·사진 저장, 줄 코드·인원만 출력.
사용: step11_wht_read.py 10"""
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))
M = int(sys.argv[1])
ARROWS = [(202, 189), (355, 189), (574, 189), (728, 189)]   # 뷰포트 좌표(dpr 1.25): 귀속 시작·끝, 지급 시작·끝


def pick(sa, x, y, m):
    sa.mouse.click(x, y); sa.wait_for_timeout(800)
    pos = sa.evaluate(r"""([x, m]) => { const t = String(m).padStart(2,'0');
        const c = [...document.querySelectorAll('div')].filter(e => { const b = e.getBoundingClientRect();
          return b.width > 0 && b.top > 195 && e.children.length == 0 && (e.innerText||'').trim() == t && Math.abs(b.left - (x - 40)) < 60; });
        return c.map(e => { const b = e.getBoundingClientRect(); return [b.left + b.width/2, b.top + b.height/2]; }); }""", [x, m])
    if len(pos) != 1:
        sys.exit(f"{m}월 항목 {len(pos)}개 @{x}")
    sa.mouse.click(*pos[0]); sa.wait_for_timeout(700)


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWTA0101" in pg.url][-1]
    for x, y in ARROWS:
        pick(sa, x, y, M)
    vals = sa.evaluate("""() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<210&&b.width>0}).map(e=>e.innerText.trim())""")
    print("기간 칸:", vals)
    resp = []
    sa.on("response", lambda r: resp.append(r) if "swta0101" in r.url.lower() else None)
    sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(5000)
    print("창:", [t[:300].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    sa.screenshot(path=os.path.join(OUT, f"SWTA0101_{M:02d}월.png"))
    for r in resp:
        try:
            j = r.json()
        except Exception:
            continue
        n = r.url.split("?")[0].rstrip("/").split("/")[-1]
        json.dump(j, open(os.path.join(OUT, f"SWTA0101_{M:02d}_{n}.json"), "w", encoding="utf-8"), ensure_ascii=False)
        print(n, type(j).__name__, list(j.keys())[:12] if isinstance(j, dict) else len(j))
