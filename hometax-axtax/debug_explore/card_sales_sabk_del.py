# -*- coding: utf-8 -*-
"""★쓰기(apply 때만): 매입매출전표(SABK0103)에서 카드매출(유형 17) 전표 한 장 삭제 — 카드 화면 재전송 시험용.
사용: python -I card_sales_sabk_del.py 명단번호 YYYYMMDD 전표번호 look|apply   (10/1 이전·유형17 아니면 멈춤)"""
import os, sys, json, collections
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.stdout.reconfigure(encoding="utf-8")
import ilove_slip_axtax as S, wehago_card_sales_axtax as M
from playwright.sync_api import sync_playwright
D = ".WSC_LUXConfirm:visible, .WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
n, dt, no, step = int(sys.argv[1]), sys.argv[2], int(sys.argv[3]), sys.argv[4]
assert dt >= "20261001", "10월 이전 금지"
(idx, name, biz), = M.targets({n})
S.FIRM = name; S.YEAR = 2026
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "카드매출재전송")
os.makedirs(OUT, exist_ok=True)

def wait_dlg(sa, sec=6):
    for _ in range(sec * 2):
        t = sa.locator(D).all_inner_texts()
        if t: return t
        sa.wait_for_timeout(500)
    return []

def q(sa):
    if sa.locator(".fake_inputbox:visible").count() < 2:
        sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows, _ = S.query(sa, int(dt[4:6])); sa.wait_for_timeout(1500)
    G = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    return rows, G

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa, _ = S.open_screen(c)
    rows, G = q(sa)
    mine = lambda r: str(r.get("da_date")) == dt and int(r.get("no_acct") or 0) == no
    hit = [r for r in rows if mine(r)]
    gi = [i for i, g in enumerate(G) if mine(g)]
    if len(hit) != 1 or len(gi) != 1 or hit[0].get("ty_mth2") != 17:
        sys.exit(f"응답 {len(hit)}줄·그리드 {len(gi)}줄·유형 {[h.get('ty_mth2') for h in hit]} — 멈춤")
    others = collections.Counter((g.get("da_date"), g.get("no_acct"), g.get("sq_sbguid")) for g in G if not mine(g))
    json.dump(hit[0], open(os.path.join(OUT, f"{n}_{dt}_{no}.json"), "w", encoding="utf-8"), ensure_ascii=False)
    print("대상", {k: hit[0].get(k) for k in ("da_date", "no_acct", "ty_mth2", "cd_trade", "nm_good", "sq_sbguid")})
    i = gi[0]
    sa.evaluate("() => Grids.getActiveGrid().checkAll(false)")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.checkRow({i}, true); g.setCurrent({{dataRow: {i}}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
    if sa.evaluate("() => Grids.getActiveGrid().getCheckedRows()") != [i]: sys.exit("체크 줄 다름 — 멈춤")
    sa.keyboard.press("F5")
    t = wait_dlg(sa); print("창", [x.replace("\n", " / ")[:150] for x in t])
    if step != "apply" or len(t) != 1 or "삭제" not in t[0]:
        if t: sa.locator(D).get_by_role("button", name="취소").first.click(); sa.wait_for_timeout(1000)
        t2 = sa.locator(D).all_inner_texts(); print("뒤", t2)
        if t2: sa.locator(D).get_by_role("button", name="확인").first.click()
        sa.evaluate("() => Grids.getActiveGrid().checkAll(false)"); print("취소함"); sys.exit(0)
    sa.locator(D).get_by_role("button", name="확인 (Tab)").click()
    t2 = wait_dlg(sa, 4); print("뒤 창", [x.replace("\n", " / ")[:150] for x in t2])
    if t2: sa.locator(D).get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(1000)
    rows, G = q(sa)
    oth = collections.Counter((g.get("da_date"), g.get("no_acct"), g.get("sq_sbguid")) for g in G if not mine(g))
    print("남은 대상", len([g for g in G if mine(g) and g.get("sq_sbguid") == hit[0]["sq_sbguid"]]), "다른 전표 그대로", oth == others)
