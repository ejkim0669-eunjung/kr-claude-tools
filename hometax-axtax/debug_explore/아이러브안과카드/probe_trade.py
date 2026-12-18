# 거래처 Code 칸에 '원장님' 넣고 Enter → 뜨는 창 캡처 → '취소(esc)' 버튼으로 닫기 (일회용)
import importlib.util, sys, re
sys.stdout.reconfigure(encoding="utf-8")
s = importlib.util.spec_from_file_location("au", r"C:\hometax-axtax\wehago_autoslip_send_axtax.py")
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
    sc = [x for x in ctx.pages if "SAAC0105" in x.url][0]
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    k = sc.evaluate("()=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);if(String(v.nm_acctit_cha).includes('원장님'))return v.da_sbook+'-'+v.sq_sbook}}")
    print("줄", k)
    au.click_cell(sc, k, "cd_trade", "GRID_TOP")
    sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(300)
    sc.keyboard.insert_text(sys.argv[1]); sc.wait_for_timeout(300); sc.keyboard.press("Enter"); sc.wait_for_timeout(3000)
    sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\057621199706\scratchpad\trade.png")
    btn = sc.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$"))
    print("취소 버튼", btn.count())
