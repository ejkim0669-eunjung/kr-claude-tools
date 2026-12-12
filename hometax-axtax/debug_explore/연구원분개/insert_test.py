# -*- coding: utf-8 -*-
"""도화구조 10월 급여 전표 연구원 줄 나누기 (2026-12-07, 사용자 '시험해줘' → '마무리해줘').
거래처 없는 80400 줄(남은 연구원 합)에서 연구원마다: Insert 키로 줄 넣기(구분3·804·거래처·지급액계·적요) → 재조회 저장 확인 → 원래 줄 금액 줄임(차대 유지).
마지막 한 명은 줄을 넣지 않고 원래 줄에 거래처만 붙인다(금액은 이미 그 사람 몫). 칸마다 지금 값 확인 뒤에만 씀(edit). 금액은 결과 파일에만.
첫 시험(정광열 1줄)은 2026-12-07 21:5x 에 이 방식으로 됨 — 화면지도 33-2."""
import sys, os, datetime
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright

w.FIRM = "도화구조"
w.ACCT, w.ACCT_IN, w.RESEARCHERS = w.FIRMS[w.FIRM]
Y, M, DAY = 2026, 10, 23
logf = open(os.path.join(w.OUT, f"삽입_{datetime.datetime.now():%m%d_%H%M}.txt"), "w", encoding="utf-8")
log = lambda s, secret="": (w.say(s), logf.write(s + (" " + secret if secret else "") + "\n"), logf.flush())
a = lambda r: int(r.get("mn_bungae1") or 0)
DAYS = f"{M:02d}{DAY}"


def slip(sa, tot):
    """tot=None 이면 차변 합이 가장 큰 급여 전표 (줄 넣은 직후·원래 줄 줄이기 전엔 합이 급여대장보다 큼)."""
    rows = w.show_period(sa, DAYS, DAYS)
    _, idx = w.pay_slip(rows, Y, M, tot)
    return rows, idx, rows[idx[0]]["no_acct"]


def lump(rows, idx):
    L = [i for i in idx if rows[i]["cd_acctit"] == "80400" and not rows[i].get("cd_trade")]
    if len(L) != 1:
        raise w.Stop(f"거래처 없는 80400 줄 {len(L)}개 — 멈춤")
    return L[0]


def insert_one(sa, rows, idx, L, code, amt):
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {L + 1}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
    sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
    dl = [t.strip()[:80] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl:
        raise w.Stop(f"Insert 뒤 창 {dl}")
    g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
    if new != [L + 1] or g[L + 1].get("no_acct") != rows[L]["no_acct"]:
        raise w.Stop(f"새 줄 위치 {new} — 예상 {L + 1} 아님 (저장 안 된 빈 줄은 재조회하면 사라짐)")
    for col, val in (("ty_gubn", "3"), ("cd_acctit", "804"), ("cd_trade", code), ("mn_bungae1", str(amt)), ("nm_remark", w.REMARK)):
        w.edit(sa, L + 1, col, "", val)


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    pay = w.read_pay(c, Y, M, DAY)
    tot = sum(x["지급액계"] for x in pay.values())
    want = {w.RESEARCHERS[n]: x["지급액계"] for n, x in pay.items() if x.get("연구개발비")}
    sa.bring_to_front()
    try:
        rows, idx, no = slip(sa, None)
        have = {rows[i].get("cd_trade") for i in idx if rows[i]["cd_acctit"] == "80400"}
        todo = [k for k in want if k not in have]
        L = lump(rows, idx)
        extra = a(rows[L]) - sum(want[k] for k in todo)   # 지난번에 줄은 넣고 원래 줄을 못 줄인 몫
        if extra:
            if sum(a(rows[i]) for i in idx) != tot + extra or extra not in [want[k] for k in have if k in want]:
                raise w.Stop("원래 80400 줄 금액이 맞지 않음(넣은 줄 하나 몫도 아님) — 멈춤")
            w.edit(sa, L, "mn_bungae1", a(rows[L]), a(rows[L]) - extra)
            log("  지난번 넣은 줄 몫만큼 원래 줄 금액 줄임(이어받기)")
            rows, idx, no = slip(sa, tot)
            L = lump(rows, idx)
        log(f"전표 {no}: 연구원 {len(want)}명 중 줄 없는 {len(todo)}명")
        last, ins = todo[-1], todo[:-1]
        for code in ins:
            insert_one(sa, rows, idx, L, code, want[code])
            rows, idx, no = slip(sa, None)
            mine = [i for i in idx if rows[i]["cd_acctit"] == "80400" and rows[i].get("cd_trade") == code]
            if len(mine) != 1 or a(rows[mine[0]]) != want[code]:
                raise w.Stop(f"{code} 줄 저장 확인 실패")
            L = lump(rows, idx)
            w.edit(sa, L, "mn_bungae1", a(rows[L]), a(rows[L]) - want[code])
            log(f"  {code} 줄 넣음·원래 줄 금액 줄임")
            rows, idx, no = slip(sa, tot)
        L = lump(rows, idx)
        if a(rows[L]) != want[last]:
            raise w.Stop("남은 줄 금액 ≠ 마지막 연구원 지급액계 — 멈춤")
        w.edit(sa, L, "cd_trade", "", last)
        log(f"  {last} 거래처를 원래 줄에 붙임")
        rows, idx, no = slip(sa, tot)
        st, _, _, why = w.plan(rows, idx, pay)
        s = [sum(int(r.get(k) or 0) for r in rows if r.get("no_acct") == no) for k in ("mn_bungae1", "mn_bungae2")]
        log(f"재조회: {st} — {why} | 차대 같음 {s[0] == s[1]}")
    except w.Stop as e:
        sa.screenshot(path=os.path.join(w.OUT, "삽입_멈춤.png"))
        log(f"멈춤 — {e}")
