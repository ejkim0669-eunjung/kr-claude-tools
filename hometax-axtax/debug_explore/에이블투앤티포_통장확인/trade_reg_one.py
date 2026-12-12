# 일반전표 미지급금 빈 거래처 칸에 사업소득자 이름 → '거래처등록' 창(이름 같을 때만) → 등록(tab) → 재조회로 그 줄 코드 확인. ★쓰기(거래처 새로 만듦)
# 사용: python -I trade_reg_one.py 20261102 5
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
dt, no = int(sys.argv[1]), sys.argv[2]
x = [t for t in json.load(open(r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\사업소득자_미지급금_코드.json", encoding="utf-8"))["left"] if t["da_date"] == dt and t["no_acct"] == no][0]
w.FIRM = "에이블투앤티포"
key = lambda g: g.get("da_date") == dt and str(g.get("no_acct")) == no and g.get("cd_acctit") == "25300" and g.get("nm_remark") == x["remark"]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    G = w.show_period(sa, "0101", "1210")
    h = [i for i, g in enumerate(G) if key(g) and not str(g.get("cd_trade") or "").strip()]
    if len(h) != 1: sys.exit(f"빈 줄 {len(h)}개 — 멈춤")
    i = h[0]
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
    sa.keyboard.insert_text(x["name"]); sa.wait_for_timeout(1500)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(D).all_inner_texts()
    if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == x["name"]):
        print("예상과 다른 창", [s[:200] for s in t])
        if t: sa.locator(D).get_by_role("button", name="취소(esc)").click()
        sa.evaluate("()=>{try{Grids.getActiveGrid().cancel()}catch(e){}}"); sys.exit("멈춤")
    sa.locator(D).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
    print("등록 뒤 창", [s[:200].replace("\n", " / ") for s in sa.locator(D).all_inner_texts()])
    G2 = w.show_period(sa, "0101", "1210")
    r = [g for g in G2 if key(g)]
    print("재조회", [(str(g.get("cd_trade")).strip(), g.get("nm_trade") == x["name"]) for g in r])
