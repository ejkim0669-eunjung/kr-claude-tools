# -*- coding: utf-8 -*-
"""한국대학봉사회 일반전표 보증금 정리 (2026-12-08 사용자 요청, ★쓰기)
  acct : 미수금(12000) 중 임대보증금 짐작 줄(100만↑·10만 단위, 같은 금액 보증금이 있거나 월세 배수가 아님) → 계정 29400
  code : 임대보증금·선수보증금 줄 중 같은 호수·이름의 매출 거래처와 코드가 다른 줄 → 매출 거래처 코드
사용: python -I deposit_fix.py acct|code          미리보기(읽기만)
      python -I deposit_fix.py acct|code --apply [--max N]
줄은 날짜·전표·계정·구분·적요·금액·거래처가 모두 맞는 줄이 딱 하나일 때만, 편집칸 지금 값이 예상값일 때만 고침. 끝에 재조회 대조.
자료 json 은 gl_deposit_dump.py·sabk0103_dump.py 가 만든 것(고치기 전 새로 뽑을 것)."""
import sys, os, json, time, argparse, collections, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE); sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
import wehago_trade_code_axtax as T
import move_inout_sheet as MS
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한국대학봉사회"
a_ = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)


def plan_acct(D, S):
    sale = collections.defaultdict(set)
    for s in S:
        if str(s["ty_mth"]) == "1": sale[MS.c10(s["cd_trade"])].add(int(s.get("mn_sum") or 0))
    deps = {a_(r) for r in D if r["cd_acctit"] == "29400"}
    # 2026-12-08 사람 확인으로 뺌: 같은 거래처가 3달 넘게 받는 금액(301호 월말 입금 = 월세), 적요 차입, 부원모터스(보증금 아님)
    seen = collections.defaultdict(set)
    for r in D:
        if r["cd_acctit"].startswith("120") and (r.get("cd_trade") or "").strip():
            seen[MS.c10(r["cd_trade"])].add(str(r["da_date"])[4:6])
    out = []
    for r in D:
        v = a_(r)
        rm = T.key(r.get("nm_remark"))
        if "차입" in rm or "부원모터스" in rm or (MS.c10(r.get("cd_trade")).strip() and len(seen[MS.c10(r["cd_trade"])]) > 3):
            continue
        if r["cd_acctit"].startswith("120") and v >= 1000000 and v % 100000 == 0:
            mult = any(x and v % x == 0 for x in sale[MS.c10(r.get("cd_trade"))])
            if v in deps or not mult:
                out.append((r, "cd_acctit", "12000", "294", lambda g: g.get("cd_acctit") == "29400"))
    return out


def plan_code(D, S):
    rows, _, _ = MS.build(S, [r for r in D if not r["cd_acctit"].startswith("120")])
    fix = {}
    for h in rows:
        for old in h.get("보증금코드", "").split():
            fix[old] = h["거래처코드"]
    return [(r, "cd_trade", MS.c10(r["cd_trade"]), fix[MS.c10(r["cd_trade"])], (lambda new: lambda g: MS.c10(g.get("cd_trade")) == new)(fix[MS.c10(r["cd_trade"])]))
            for r in D if r["cd_acctit"] in ("29400", "26300") and MS.c10(r.get("cd_trade")) in fix]


def same(g, r):
    return all(g.get(k) == r.get(k) for k in ("da_date", "no_acct", "cd_acctit", "ty_gubn")) and T.key(g.get("nm_remark")) == T.key(r.get("nm_remark")) \
        and a_(g) == a_(r) and MS.c10(g.get("cd_trade")) == MS.c10(r.get("cd_trade"))


def put(sa, i, col, old, new):
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: '{col}'}}); }}"); sa.wait_for_timeout(600)
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(600)
    v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null; }")
    if v is None or (MS.c10(v) if col == "cd_trade" else str(v).strip()) != old:
        sa.evaluate("() => Grids.getActiveGrid().cancel()")
        raise W.Stop(f"{i}번 줄 {col} 편집칸 값이 예상과 다름 — 안 쓰고 멈춤")
    sa.evaluate("() => document.activeElement.select()")
    sa.keyboard.press("Backspace"); sa.keyboard.insert_text(new); sa.wait_for_timeout(1500)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
    dl = [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
    if dl:
        raise W.Stop(f"창이 뜸 {dl} — 사람 확인")


def apply_on(sa, G, todo):
    """일반전표 그리드(G=지금 띄운 1년치 줄)에서 todo 줄을 고치고 재조회 대조 → 새 줄들. 맞는 줄이 딱 하나가 아니면 멈춤."""
    last = f"{datetime.date.today():%m%d}"
    pos = []
    for r, *_ in todo:
        hit = [i for i, g in enumerate(G) if same(g, r) and i not in pos]
        if len(hit) != 1:
            raise W.Stop(f"{r['da_date']} 전표 {r['no_acct']} 맞는 줄 {len(hit)}개 — 멈춤")
        pos.append(hit[0])
    for (r, col, old, new, _), i in zip(todo, pos):
        g = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
        if not same(g, r):
            raise W.Stop(f"{i}번 줄이 바뀜 — 멈춤")
        put(sa, i, col, old, new)
    time.sleep(1)
    G2 = W.show_period(sa, "0101", last)
    bad = [r for (r, *_, ok), i in zip(todo, pos) if not (i < len(G2) and G2[i].get("da_date") == r["da_date"] and G2[i].get("no_acct") == r["no_acct"] and ok(G2[i]))]
    print(f"재조회: {len(todo) - len(bad)}줄 확인, 다름 {len(bad)}")
    if bad:
        raise W.Stop("재조회 다름 — 사람 확인")
    return G2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("what", choices=["acct", "code", "back"])
    ap.add_argument("--remark", help="back: 적요에 이 글자가 든 임대보증금 줄을 미수금으로 되돌림")
    ap.add_argument("--rows", help="back: 날짜:전표 를 쉼표로 (예 20260131:10,20260407:11)")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--max", type=int)
    a = ap.parse_args()
    D, S = json.load(open(MS.GL, encoding="utf-8")), json.load(open(MS.SLIPS, encoding="utf-8"))
    if a.what == "back":   # 사람이 보증금 아니라고 한 줄(2026-12-08 부원모터스)
        todo = [(r, "cd_acctit", "29400", "120", lambda g: g.get("cd_acctit") == "12000") for r in D
                if r["cd_acctit"] == "29400" and ((a.remark and T.key(a.remark) in T.key(r.get("nm_remark")))
                                                   or f"{r['da_date']}:{r['no_acct']}" in (a.rows or "").split(","))]
    else:
        todo = (plan_acct if a.what == "acct" else plan_code)(D, S)
    todo = todo[:a.max]
    print(f"{a.what}: 고칠 줄 {len(todo)}")
    for r, col, old, new, _ in todo:
        print(f"  {r['da_date']} 전표 {r['no_acct']} {r['cd_acctit']} 구분{r['ty_gubn']} {r.get('nm_remark')} ({len(str(a_(r)))}자리) {col}")
    if not a.apply or not todo:
        return
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        sa = W.open_slip(c); sa.bring_to_front()
        apply_on(sa, W.show_period(sa, "0101", f"{datetime.date.today():%m%d}"), todo)

if __name__ == "__main__":
    try:
        main()
    except W.Stop as e:
        print("멈춤 —", e); sys.exit(1)
