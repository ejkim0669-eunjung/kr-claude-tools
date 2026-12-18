"""12월 급여 반영 재계산: 조회→'취소'(저장값 버림, 새로 계산)→표 내림→Code 103 두 칸 다시 입력→조회 '확인'→캡처."""
import sys, re, time; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
S = 1.25
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url and "yminsa=2026" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    puts = []
    sa.on("request", lambda r: puts.append(r.post_data or "") if r.method == "PUT" and "swre0104" in r.url else None)
    def query(btn):
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(2500)
        if sa.get_by_text("기존데이터를 불러오시겠습니까", exact=False).filter(visible=True).count():
            b = sa.get_by_role("button", name=btn, exact=True).filter(visible=True)
            if b.count() != 1: raise SystemExit(f"{btn} 버튼 {b.count()}개")
            b.first.click()
        sa.wait_for_timeout(5000)
    query("취소")
    sa.mouse.move(960 / S, 600 / S); sa.mouse.wheel(0, 2000); sa.wait_for_timeout(1000)
    for x, val in ((972, "8454206"), (1137, "2820000")):
        sa.mouse.click(x / S, 760 / S); sa.wait_for_timeout(600)
        sa.keyboard.type(val, delay=60); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
        emp = re.findall(r"cd_emp=(\w+)", puts[-1] if puts else "")
        print("PUT", emp)
        if emp != ["103"]: raise SystemExit("103 아닌 줄에 저장됨 — 멈춤")
    query("확인")
    sa.screenshot(path=OUT + r"\아이러브안과_퇴직급여추계액_2026-12_12월반영_위.png")
    sa.mouse.move(960 / S, 600 / S); sa.mouse.wheel(0, 2000); sa.wait_for_timeout(1000)
    sa.screenshot(path=OUT + r"\아이러브안과_퇴직급여추계액_2026-12_12월반영_아래.png")
