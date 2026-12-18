# 읽기만: 원장 81900 → '임대료' 첫 줄 눌러 오른쪽 전표상세정보 글자·응답 저장
import sys, os, re, json; sys.stdout.reconfigure(encoding="utf-8")
HERE=os.path.dirname(os.path.abspath(__file__))
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa=[x for x in c.pages if "/account/SABK0107" in x.url and "한미에프" in x.locator("body").inner_text()[:3000]][0]; sa.bring_to_front()
    got=[]; sa.on("response", lambda r: got.append(r) if "sabk0107" in r.url.lower() and "jungi_slip" not in r.url else None)
    cell=sa.locator("div,td,span", has_text=re.compile(r"^\s*819\s*$")).locator("visible=true")
    sa.mouse.move(250,600)
    for _ in range(40):
        if cell.count(): break
        sa.mouse.wheel(0,300); sa.wait_for_timeout(400)
    cell.first.click(); sa.wait_for_timeout(3500)
    row=sa.locator("div,td,span", has_text=re.compile(r"^\s*임대료\s*$")).locator("visible=true")
    print("임대료 칸", row.count()); row.first.click(); sa.wait_for_timeout(3000)
    sa.screenshot(path=os.path.join(HERE,"rent_detail.png"))
    for r in got:
        print(re.sub(r"[?&]timestamp.*","",r.url)[-90:])
        try: json.dump(r.json(), open(os.path.join(HERE,"rent_detail_"+r.url.split("/")[-2]+".json"),"w",encoding="utf-8"),ensure_ascii=False,default=str)
        except Exception: pass
