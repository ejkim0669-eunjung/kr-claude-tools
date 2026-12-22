import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "smarta" in x.url][0]
    if sa.locator("button:visible", has_text=re.compile(r"^\s*이전화면\s*$")).count():
        sa.locator("button:visible", has_text=re.compile(r"^\s*이전화면\s*$")).click(); sa.wait_for_timeout(4000)
    print("제목", sa.locator("h1:visible").all_inner_texts()[:2])
    b = sa.locator("button:visible", has_text=re.compile(r"^\s*급여명세서\s*$")).first
    bb = b.bounding_box(); print(bb)
    # 오른쪽 붙은 화살표 버튼
    sa.mouse.click(bb["x"] + bb["width"] + 8, bb["y"] + bb["height"] / 2); sa.wait_for_timeout(1500)
    print("목록", [t for t in sa.locator("li:visible").all_inner_texts() if t.strip()][:20])
    sa.screenshot(path=os.path.join(D, "slip1.png"))
