# 홈택스 열린 화면의 표에서 '에스알' 줄 읽기(읽기만, 아무것도 안 누름) — 2026-12-10
import sys, os, json
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = [x for x in c.pages if "hometax.go.kr" in x.url]
    print("홈택스 탭", len(pg))
    pg = pg[-1]
    if pg.locator("input[type=password]:visible").count():
        sys.exit("로그인 화면 — 멈춤")
    pg.screenshot(path=os.path.join(HERE, "홈택스_목록.png"))
    data = []
    for f in pg.frames:
        try:
            data += f.evaluate("""()=>{const out=[];const hs=[...document.querySelectorAll('th')].filter(t=>t.offsetParent).map(t=>t.innerText.trim());
              for(const tr of document.querySelectorAll('tr')){ if(!tr.offsetParent) continue; const t=tr.innerText; if(/에스알/.test(t)) out.push([...tr.querySelectorAll('td')].map(td=>td.innerText.trim()));}
              return out.length?[{hs, out}]:[];}""")
        except Exception as e:
            pass
json.dump(data, open(os.path.join(HERE, "홈택스_에스알.json"), "w", encoding="utf-8"), ensure_ascii=False)
for d in data:
    print("머리", d["hs"][:30])
    for r in d["out"]: print(len(r), "칸")
