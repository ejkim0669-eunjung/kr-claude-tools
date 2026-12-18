# 차변계정 칸에 이름 넣고 Enter → 뜨는 코드도움 창 캡처 → '취소(esc)' 버튼 (일회용, 값 안 바뀜)
import importlib.util, sys, re
sys.stdout.reconfigure(encoding="utf-8")
s = importlib.util.spec_from_file_location("au", r"C:\hometax-axtax\wehago_autoslip_send_axtax.py")
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
    sc = [x for x in ctx.pages if "SAAC0105" in x.url][0]
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    k = sys.argv[1]
    au.click_cell(sc, k, "nm_acctit_cha", "GRID_TOP")
    sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(500)
    sc.keyboard.press("Control+a"); sc.keyboard.press("Delete"); sc.keyboard.insert_text(sys.argv[2]); sc.wait_for_timeout(400)
    sc.keyboard.press("Enter"); sc.wait_for_timeout(3000)
    sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\057621199706\scratchpad\acct.png")
    b = sc.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$"))
    print("취소버튼", b.count())
