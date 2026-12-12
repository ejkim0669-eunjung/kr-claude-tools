# ★쓰기(사용자 2026-12-11 '미지급금에 이태희로 코드 걸어줘'): 경조 미지급금 20줄 중 첫 줄에서 '이태희' 거래처등록(창 이름 같을 때만) → 받은 코드를 나머지 줄에 → 재조회 대조
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
NAME = "이태희"; DLG = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
D = os.path.dirname(os.path.abspath(__file__))
tgt = lambda g: str(g.get("cd_acctit")) == "25300" and g.get("nm_trade") == NAME and str(g.get("nm_remark") or "")[:3] in ("조의금", "축의금")
blank = lambda g: not str(g.get("cd_trade") or "").strip()
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    G = W.show_period(sa, "0101", "0630")
    before = {(g["da_date"], g["no_acct"], g.get("sq_acttax2")): (g.get("cd_trade"), g.get("nm_trade"), g.get("cd_acctit"), g.get("mn_bungae1"), g.get("mn_bungae2"), g.get("nm_remark")) for g in G if g.get("da_date")}
    h = [i for i, g in enumerate(G) if tgt(g)]
    if len(h) != 20: sys.exit(f"대상 줄 {len(h)}개 — 20 아님, 멈춤")
    codes = {str(G[i].get("cd_trade")).strip() for i in h if not blank(G[i])}
    if not codes:   # 첫 줄에서 등록
        i = h[0]
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(800)
        sa.keyboard.insert_text(NAME); sa.wait_for_timeout(1500)
        sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
        t = sa.locator(DLG).all_inner_texts()
        if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == NAME):
            print("예상과 다른 창", [s[:200] for s in t])
            if t: sa.locator(DLG).get_by_role("button", name="취소(esc)").click()
            sa.evaluate("()=>{try{Grids.getActiveGrid().cancel()}catch(e){}}"); sys.exit("멈춤")
        sa.locator(DLG).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
        print("등록 뒤 창", [s[:200].replace("\n", " / ") for s in sa.locator(DLG).all_inner_texts()])
        G = W.show_period(sa, "0101", "0630")
        h = [i for i, g in enumerate(G) if tgt(g)]
        codes = {str(G[i].get("cd_trade")).strip() for i in h if not blank(G[i])}
    if len(codes) != 1: sys.exit(f"코드 {codes} — 하나 아님, 멈춤")
    code = codes.pop(); print("이태희 코드 자리수", len(code), "끝", code[-3:])
    for i in h:
        if blank(G[i]):
            W.edit(sa, i, "cd_trade", "", code)
    G2 = W.show_period(sa, "0101", "0630")
    h2 = [g for g in G2 if str(g.get("cd_acctit")) == "25300" and str(g.get("nm_remark") or "")[:3] in ("조의금", "축의금")]
    ok = [g for g in h2 if str(g.get("cd_trade")).strip() == code and g.get("nm_trade") == NAME]
    print("재조회 경조 미지급금", len(h2), "줄, 이태희 코드", len(ok))
    after = {(g["da_date"], g["no_acct"], g.get("sq_acttax2")): (g.get("cd_trade"), g.get("nm_trade"), g.get("cd_acctit"), g.get("mn_bungae1"), g.get("mn_bungae2"), g.get("nm_remark")) for g in G2 if g.get("da_date")}
    ch = [k for k in set(before) | set(after) if before.get(k) != after.get(k)]
    print("바뀐 줄", len(ch), "— 그중 경조 미지급금 아닌 줄", [k for k in ch if not (after.get(k) and after[k][2] == "25300" and str(after[k][5])[:3] in ("조의금", "축의금"))])
