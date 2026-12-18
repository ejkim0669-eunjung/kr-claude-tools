# 거래처 Code 칸 입력 과정 캡처 (Enter 전/후), 일회용
import importlib.util, sys, re
sys.stdout.reconfigure(encoding="utf-8")
s = importlib.util.spec_from_file_location("au", r"C:\hometax-axtax\wehago_autoslip_send_axtax.py")
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)
SP = r"C:\Users\admin\AppData\Local\Temp\claude\s\057621199706\scratchpad\\"
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
    sc = [x for x in ctx.pages if "SAAC0105" in x.url][0]
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    k = sys.argv[1]
    au.click_cell(sc, k, "cd_trade", "GRID_TOP")
    print("현재", sc.evaluate("()=>{const g=Grids.getActiveGrid();return g.getCurrent()}"))
    sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(500)
    print("focus", sc.evaluate("()=>{const e=document.activeElement;return e.tagName+' '+e.className+' '+(e.value||'')}"))
    sc.keyboard.insert_text("원장님"); sc.wait_for_timeout(500)
    print("focus후", sc.evaluate("()=>{const e=document.activeElement;return e.tagName+' '+(e.value||'')}"))
    sc.screenshot(path=SP + "t1.png", clip={"x": 0, "y": 220, "width": 1000, "height": 120})
    sc.keyboard.press("Enter"); sc.wait_for_timeout(4000)
    sc.screenshot(path=SP + "t2.png")
    print("취소", sc.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$")).count())
    print(sc.evaluate(au.ROW_VAL, [k, "nm_trade"]), sc.evaluate(au.ROW_VAL, [k, "cd_trade"]))
