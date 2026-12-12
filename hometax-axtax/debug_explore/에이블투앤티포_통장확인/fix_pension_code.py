# ★쓰기: 국민은행 이체 미지급금 차변 줄에 잘못 붙은 국민연금(0000000346) → 사람 거래처. 코드 None 이면 이름으로 거래처등록. 재조회 확인.
import sys, calendar
sys.path.insert(0, r"C:\hometax-axtax"); sys.path.insert(0, r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
D = ".WSC_LUXConfirm:visible, .WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
TODO = [(20261126, "2", "이경민", "0000000343"), (20261201, "3", "서혜진", None), (20261202, "3", "김은혜", "0000000200")]
w.FIRM = "에이블투앤티포"

def reg_edit(sa, i, old, name):
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
    v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' ? e.value : null; }")
    if str(v or "").strip() != str(old):
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); sys.exit(f"편집칸 값 다름 — 멈춤")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(name); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(D).all_inner_texts()
    if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == name):
        if t: sa.locator(D).get_by_role("button", name="취소(esc)").click()
        sa.evaluate("()=>{try{Grids.getActiveGrid().cancel()}catch(e){}}"); sys.exit(f"{name} 등록 창 다름 {[x[:80] for x in t]} — 멈춤")
    sa.locator(D).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
    if sa.locator(D).count(): sys.exit(f"등록 뒤 창 {sa.locator(D).all_inner_texts()} — 멈춤")

def show(sa, dt):
    m = str(dt)[4:6]; G = w.show_period(sa, m + "01", m + str(calendar.monthrange(2026, int(m))[1])); n = -1
    for _ in range(20):
        if len(G) == n and n > 0: return G
        n = len(G); sa.wait_for_timeout(1500); G = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    for dt, no, name, code in TODO:
        G = show(sa, dt)
        h = [i for i, g in enumerate(G) if g.get("da_date") == dt and str(g.get("no_acct")) == no and g["cd_acctit"] == "25300"
             and str(g.get("ty_gubn")) == "3" and str(g.get("cd_trade") or "").strip() == "0000000346" and name in str(g.get("nm_remark"))]
        if len(h) != 1: print(dt, no, f"맞는 줄 {len(h)}개 — 건너뜀"); continue
        if code: w.edit(sa, h[0], "cd_trade", "0000000346", code)
        else: reg_edit(sa, h[0], "0000000346", name)
        G2 = show(sa, dt)
        r = [g for g in G2 if g.get("da_date") == dt and str(g.get("no_acct")) == no and g["cd_acctit"] == "25300" and str(g.get("ty_gubn")) == "3"]
        print(dt, no, "재조회", [(str(g.get("cd_trade")).strip(), g.get("nm_trade") == name) for g in r])
