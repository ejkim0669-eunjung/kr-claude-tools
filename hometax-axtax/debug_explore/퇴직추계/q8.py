"""열린 급여 SmartA 탭에서 메뉴검색으로 SWSA0105 월별급상여수당지급현황 열기, 응답 URL 기록 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url and "yminsa=2026" in x.url]
    if len(sa) != 1: raise SystemExit(f"SmartA 탭 {len(sa)}개")
    sa = sa[0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r) if "smarta" in r.url and r.request.method in ("GET","POST") and "json" in (r.headers.get("content-type") or "") else None)
    box = sa.get_by_placeholder("메뉴명을 입력해주세요.(F10)")
    box.fill("월별급상여수당지급현황"); sa.wait_for_timeout(1500)
    print([t[:40] for t in sa.locator("li:visible, a:visible").all_inner_texts() if "월별급상여" in t][:5])
    sa.locator(":is(li,a):visible", has_text="월별급상여수당지급현황").last.click(); sa.wait_for_timeout(6000)
    print("URL", sa.url[:90])
    sa.screenshot(path=OUT + r"\q8.png")
    for r in got: print("RESP", r.url[:140])
