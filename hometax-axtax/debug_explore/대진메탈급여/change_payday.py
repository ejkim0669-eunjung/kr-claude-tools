# 태이재 급여자료입력 → [지급일자] → '근로소득 이동, 복사, 삭제' 창 → 귀속월 → 오른쪽 지급자료 → [지급일자변경] (2026-12-10)
# 사용: python -I change_payday.py 11 20261105 20261205 look|apply   (look = 변경 창까지 보고 닫음, apply = 새 날짜 넣고 확인 ★쓰기)
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
HERE = os.path.dirname(os.path.abspath(__file__))
m, old, new, step = int(sys.argv[1]), sys.argv[2], sys.argv[3], sys.argv[4]
def texts(sa): return [t[:300].replace("\n", " / ") for t in sa.locator(D).all_inner_texts()]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "7278103528", "대진메탈")
    if not sa: sys.exit(why)
    try:
        sa.get_by_role("button", name="지급일자", exact=True).click(); sa.wait_for_timeout(2000)
        go = sa.locator(D).filter(has_text="지급일자]를 실행")
        if go.count(): go.get_by_role("button", name="확인").click(); sa.wait_for_timeout(4000)
        dlg = sa.locator(D).filter(has_text="근로소득 이동, 복사, 삭제")
        if dlg.count() != 1: sys.exit("이동·복사·삭제 창 안 뜸: " + str(texts(sa)))
        dpr = sa.evaluate("devicePixelRatio")
        with sa.expect_response(lambda r: f"ym_rvrs=2026{m:02d}" in r.url, timeout=15000) as rr:
            sa.mouse.click(542 / dpr, (187 + 35 * (m - 1)) / dpr)   # 왼쪽 귀속월 줄 (01 이 187, 줄 35 — 화면 사진 1920 기준)
        sa.wait_for_timeout(2000)
        rows = rr.value.json()
        rows = rows if isinstance(rows, list) else next((v for v in rows.values() if isinstance(v, list)), [])
        print("오른쪽 지급자료:", [(x.get("dt_pay"), x.get("fg_pay"), x.get("num")) for x in rows])
        hit = [i for i, x in enumerate(rows) if re.sub(r"\D", "", str(x.get("dt_pay")))[:8] == old]
        if len(hit) != 1 or len(rows) != 1: sys.exit(f"지급일 {old} 줄이 하나뿐이 아님 — 멈춤")
        sa.mouse.click(1078 / dpr, 187 / dpr); sa.wait_for_timeout(1000)
        sa.screenshot(path=os.path.join(HERE, "지급일자변경_전.png"))
        dlg.get_by_role("button", name="지급일자변경").click(); sa.wait_for_timeout(2000)
        print("변경 창:", texts(sa))
        sa.screenshot(path=os.path.join(HERE, f"지급일자변경_{step}.png"))
        if step != "look":   # 고칠 수 있게 된 지급일자 칸에 새 날짜 + Enter → 뜬 창 보기
            sa.keyboard.press("Control+a"); sa.keyboard.type(new, delay=80); sa.wait_for_timeout(500)
            sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
            print("Enter 뒤 창:", [t for t in texts(sa) if "근로소득 이동" not in t])
            sa.screenshot(path=os.path.join(HERE, "지급일자변경_입력후.png"))
            if step == "apply":
                cf = sa.locator(D).filter(has_not_text="근로소득 이동")
                print("확인할 창 수:", cf.count())
    finally:
        sa.close()
