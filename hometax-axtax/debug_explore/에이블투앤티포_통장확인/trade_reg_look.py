# 일반전표 미지급금 빈 거래처 칸에 이름을 쳐서 뜨는 창 보기(look=취소 버튼으로 닫고 g.cancel). 사용: python -I trade_reg_look.py 20261102 5
import sys, json, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
dt, no = int(sys.argv[1]), sys.argv[2]
x = [t for t in json.load(open(r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\사업소득자_미지급금_코드.json", encoding="utf-8"))["left"] if t["da_date"] == dt and t["no_acct"] == no][0]
w.FIRM = "에이블투앤티포"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    G = w.show_period(sa, "0101", "1210")
    h = [i for i, g in enumerate(G) if g.get("da_date") == dt and str(g.get("no_acct")) == no and g.get("cd_acctit") == "25300" and not str(g.get("cd_trade") or "").strip()]
    if len(h) != 1: sys.exit(f"줄 {len(h)}개")
    i = h[0]
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); }}"); sa.wait_for_timeout(600)
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(600)
    sa.keyboard.insert_text(x["name"]); sa.wait_for_timeout(1500)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(D).all_inner_texts(); print("창", [s[:400].replace("\n", " / ") for s in t])
    sa.screenshot(path=r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\거래처등록창.png")
    print("버튼", [b.strip() for b in sa.locator(D).locator("button:visible").all_inner_texts()])
