"""사원별 탭: 사원칸에 Code 103 이름 넣고 조회 → 응답 저장·캡처 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
NAME = json.load(open(OUT + r"\r0.json", encoding="utf-8"))
NAME = [x["nm_krname"] for x in NAME if str(x["cd_emp"]) == "103"][0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r))
    box = sa.get_by_placeholder("직원명으로 검색")
    print(box.count())
    box.first.click(); box.first.fill(NAME); sa.wait_for_timeout(500); box.first.press("Enter"); sa.wait_for_timeout(2500)
    sa.screenshot(path=OUT + r"\q13a.png")
