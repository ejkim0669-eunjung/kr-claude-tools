"""사원별 탭 조회 → 왼쪽 목록에서 Code 103 줄 클릭 → 오른쪽 수당별 월 응답 저장 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r))
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    lst = None
    for r in got:
        if "swsa0105" in r.url.lower():
            print("R", r.url[:120])
            try:
                j = r.json()
                if isinstance(j, list) and j and "cd_emp" in j[0] and lst is None: lst = j
            except Exception: pass
    idx = [str(x.get("cd_emp")) for x in lst].index("103")
    print("idx", idx, "rows", len(lst))
    cv = sa.locator("canvas:visible").first.bounding_box()
    hdr = sa.get_by_text("Code", exact=True).filter(visible=True).first.bounding_box()
    rowh = 35 / 1.25
    y = hdr["y"] + hdr["height"] + rowh * idx + rowh / 2 + 4
    got.clear()
    sa.mouse.click(hdr["x"] + hdr["width"] / 2 + 80, y); sa.wait_for_timeout(4000)
    sa.screenshot(path=OUT + r"\q12.png")
    for i, r in enumerate(got):
        if "swsa0105" in r.url.lower():
            print(i, r.url[:160]); open(OUT + rf"\e{i}.json", "w", encoding="utf-8").write(r.text())
