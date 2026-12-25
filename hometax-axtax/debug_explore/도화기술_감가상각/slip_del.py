# ★쓰기(apply 때만): 일반전표 한 장 삭제. 그 달만 조회 → 그 전표 줄만 체크 + 첫 줄 선택 → F5 →
#  'WSC_LUXConfirm' 창 '현재 체크된 데이터가 N건 존재합니다. 체크된 데이터를 모두 삭제하시겠습니까?'(N=그 전표 줄 수일 때만) → 확인(Tab) → 안내창 확인 → 재조회.
#  한 번에 그 줄만 지워지면 전표 줄이 없어질 때까지 되풀이. 매번 다른 전표 줄이 그대로인지 대조(다르면 멈춤).
#  (2026-12-10: F5 확인창은 WSC_LUXConfirm 이라 Dialog 선택자로는 안 보이고 1.5초 뒤에 뜸 — 기다려서 볼 것)
# 사용: python -I slip_delete.py 20260612 5 줄수 look|apply
import sys, json, calendar, collections
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
D = ".WSC_LUXConfirm:visible, .WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
dt, no, nline, step = int(sys.argv[1]), sys.argv[2], int(sys.argv[3]), sys.argv[4]
m = str(dt)[4:6]; end = m + str(calendar.monthrange(2026, int(m))[1])
w.FIRM = "도화기술"
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
key = lambda g: (g.get("da_date"), str(g.get("no_acct")), g.get("cd_acctit"), str(g.get("ty_gubn")), str(g.get("cd_trade") or "").strip(), amt(g), g.get("nm_remark"))
mine = lambda g: g.get("da_date") == dt and str(g.get("no_acct")) == no

def show(sa):
    G = w.show_period(sa, m + "01", end); n = -1
    for _ in range(20):
        if len(G) == n and n > 0: return G
        n = len(G); sa.wait_for_timeout(1500)
        G = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    sys.exit("조회 줄 수가 멈추지 않음")

def wait_dlg(sa, sec=6):
    for _ in range(sec * 2):
        t = sa.locator(D).all_inner_texts()
        if t: return t
        sa.wait_for_timeout(500)
    return []

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    G = show(sa)
    idx = [i for i, g in enumerate(G) if mine(g)]
    if len(idx) != nline: sys.exit(f"전표 줄 {len(idx)}개 — {nline} 아님, 멈춤")
    was = [g for g in json.load(open(r"C:\hometax-axtax\debug_explore\도화기술_감가상각\gl_2026.json", encoding="utf-8")) if mine(g)]
    if collections.Counter(map(key, was)) != collections.Counter(key(G[i]) for i in idx): sys.exit("승인받은 전표 내용과 다름 — 멈춤")
    others = collections.Counter(key(g) for g in G if not mine(g))
    json.dump([G[i] for i in idx], open(rf"C:\hometax-axtax\debug_explore\도화기술_감가상각\삭제전표_{dt}_{no}.json", "w", encoding="utf-8"), ensure_ascii=False)
    for rnd in range(nline):
        idx = [i for i, g in enumerate(G) if mine(g)]
        if not idx: break
        sa.evaluate("() => Grids.getActiveGrid().checkAll(false)")
        for i in idx: sa.evaluate(f"() => Grids.getActiveGrid().checkRow({i}, true)")
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {idx[0]}, column: 'nm_remark'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
        if sorted(sa.evaluate("() => Grids.getActiveGrid().getCheckedRows()")) != idx or sa.evaluate("() => Grids.getActiveGrid().getCurrent().dataRow") != idx[0]:
            sys.exit("체크·선택 줄이 그 전표와 다름 — 멈춤")
        sa.keyboard.press("F5")
        t = wait_dlg(sa); print("창", [x.replace("\n", " / ")[:120] for x in t])
        if step != "apply" or len(t) != 1 or f"현재 체크된 데이터가 {len(idx)}건 존재합니다" not in t[0] or "체크된 데이터를 모두 삭제하시겠습니까" not in t[0]:
            if t: sa.locator(D).get_by_role("button", name="취소").first.click(); sa.wait_for_timeout(1000)
            t2 = sa.locator(D).all_inner_texts()
            if t2: sa.locator(D).get_by_role("button", name="확인").first.click()
            sa.evaluate("() => Grids.getActiveGrid().checkAll(false)"); print("취소함"); sys.exit(0)
        sa.locator(D).get_by_role("button", name="확인 (Tab)").click()
        t2 = wait_dlg(sa, 4); print("뒤 창", [x.replace("\n", " / ")[:120] for x in t2])
        if t2:
            if len(t2) == 1 and "삭제" in t2[0] and "취소" not in t2[0].split("\n")[0]: sa.locator(D).get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(1000)
            else: sys.exit("뒤 창이 예상과 다름 — 멈춤(사람 확인)")
        G = show(sa)
        left = [g for g in G if mine(g)]
        oth = collections.Counter(key(g) for g in G if not mine(g))
        print(f"{rnd + 1}번째: 그 전표 줄 {len(left)}개 남음, 다른 전표 그대로 {oth == others}")
        if oth != others: sys.exit("다른 전표 줄이 바뀜 — 멈춤")
    print("끝: 그 전표 줄", len([g for g in G if mine(g)]))
