# SWBU0102 지급월 조회 → 기능 > 엑셀서식 불러오기 → 파일 넣기. step=look: 뜬 창 글자·사진만 보고 확인 안 누르고 탭 닫음.
# 사용: python -I swbu0102_upload.py 11 파일.xls look
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
HERE = os.path.dirname(os.path.abspath(__file__))
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
m, path, step = int(sys.argv[1]), sys.argv[2], sys.argv[3]
def dialogs(sa):
    return [re.sub(r"\d{6}-?\d{7}", "[주민]", t)[:400].replace("\n", " / ") for t in sa.locator(D).all_inner_texts()]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "에이블투앤티포", "에이블투앤티포")
    if not sa: sys.exit(why)
    try:
        dc.nav(sa, "SWBU0102")
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3000)
        if sa.locator("span.fakeinput:visible").first.inner_text().strip() != f"2026.{m:02d}":
            sys.exit("지급년월 안 바뀜")
        sa.locator("button#collect").click(); sa.wait_for_timeout(1500)
        try:
            with sa.expect_file_chooser(timeout=6000) as fc:
                sa.locator("li:visible", has_text="엑셀서식 불러오기").last.click()
            fc.value.set_files(path); print("파일 선택 창 → 파일 넣음")
        except Exception as e:
            print("파일 선택 창 안 뜸:", str(e)[:80])
        sa.wait_for_timeout(3000)
        print("창:", dialogs(sa))
        if step != "look":   # 추가불러오기(기존 데이터 안 지움) → 파일 선택
            dlg = sa.locator(D).filter(has_text="불러오기 방법선택")
            dlg.get_by_text("기존 데이터 삭제안하고 추가불러오기").click(); sa.wait_for_timeout(500)
            with sa.expect_file_chooser(timeout=10000) as fc:
                dlg.locator("button:visible", has_text="엑셀서식불러오기").click()
            fc.value.set_files(path); sa.wait_for_timeout(6000)
            print("파일 넣은 뒤 창:", dialogs(sa))
        sa.screenshot(path=os.path.join(HERE, f"SWBU0102_업로드_{step}.png"))
    finally:
        sa.close()
