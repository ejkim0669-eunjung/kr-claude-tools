# -*- coding: utf-8 -*-
r"""위하고 일반전표 '코드변환'으로 여러 줄 거래처를 한 번에 바꾼다 (사용자 시연 2026-12-11, 화면지도 섹션 45).
python -I wehago_code_convert_axtax.py --firm 상호 --trade 새거래처코드 [--acct 25300] [--remark 조의금,축의금] [--name 지금거래처명]
       [--blank] [--side 차변|대변] [--from MMDD] [--to MMDD] [--expect N] [--apply]
- 고를 줄: 기간 안에서 조건(계정·적요에 든 글자 중 하나·지금 거래처명·거래처코드 빈칸·차대)이 모두 맞는 줄. 조건은 계정 말고 하나 이상 필요.
- 기본=미리보기(쓰기 없음): 고른 줄 수·날짜·지금 거래처를 보여 줌.
- --apply(★쓰기, 사람이 '실제' 라고 한 뒤): 그리드 API 로 그 줄만 체크 → 아래 '코드변환'(button#Trans) → 변경후 거래처 칸에 코드 Enter
  → 확인창 '거래처 : 전체 -> 코드.이름' 의 코드가 맞을 때만 [확인] → PUT sabk0102/batch/ → 재조회: 고른 줄은 새 코드, 다른 줄은 그대로인지 대조.
"""
import sys, os, re, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
Stop = W.Stop
SIDE = {"차변": "3", "대변": "4"}
code_eq = lambda a, b: str(a or "").strip().lstrip("0") == str(b or "").strip().lstrip("0")   # 그리드 코드는 0 채운 10자리


def pick(rows, a):
    words = [w for w in (a.remark or "").split(",") if w]
    out = []
    for i, g in enumerate(rows):
        if not g.get("da_date"):
            continue
        if a.acct and str(g.get("cd_acctit")) != a.acct: continue
        if words and not any(w in str(g.get("nm_remark") or "") for w in words): continue
        if a.name and str(g.get("nm_trade") or "").strip() != a.name: continue
        if a.blank and str(g.get("cd_trade") or "").strip(): continue
        if a.side and str(g.get("ty_gubn")) != SIDE[a.side]: continue
        if a.keys and (int(g["da_date"]), str(g["no_acct"])) not in a.keys: continue
        out.append(i)
    return out


def snap(rows):
    return {(g["da_date"], g["no_acct"], g.get("sq_acttax2")): (str(g.get("cd_trade") or "").strip(), g.get("nm_trade"), g.get("cd_acctit"),
            g.get("mn_bungae1"), g.get("mn_bungae2"), g.get("nm_remark")) for g in rows if g.get("da_date")}


def foot(sa, text):
    """코드변환 창 아래 버튼(button.SAOverConfirm: 일괄삭제·취소·확인) 중 글자가 딱 text 인 것. ★일괄삭제는 부르지 않는다."""
    assert text in ("취소", "확인")
    b = [x for x in sa.locator("button.SAOverConfirm").filter(visible=True).all() if x.inner_text().strip() == text]
    if len(b) != 1:
        raise Stop(f"창 아래 '{text}' 버튼 {len(b)}개")
    b[0].evaluate("e => e.click()")   # 창 아래가 화면 밖일 때가 있어 DOM click


def popup(sa):
    """'최종 확인' 확인창 글과 그 창의 (취소, 확인) 버튼 — SAOverConfirm 이 아닌 보이는 버튼."""
    t = sa.evaluate("""() => { const c=[...document.querySelectorAll('div')].filter(e=>e.offsetParent && /최종 확인/.test(e.innerText) && /->/.test(e.innerText));
        c.sort((a,b)=>a.innerText.length-b.innerText.length); return c.length ? c[0].innerText : ''; }""")
    bs = {x.inner_text().strip(): x for x in sa.locator("button:not(.SAOverConfirm)").filter(visible=True).all() if x.inner_text().strip() in ("취소", "확인")}
    return t, bs


def ok_click(sa):
    b = [x for x in sa.locator("button.WSC_LUXButton").filter(visible=True).all() if x.inner_text().strip() == "확인"]
    if b:
        b[-1].evaluate("e => e.click()")


def convert(sa, idx, code, acct=""):
    """idx 줄만 체크 → 코드변환 창 → 변경후 거래처 = code → 확인 두 번. 저장 요청(PUT batch) 수를 돌려줌."""
    puts = []
    sa.on("request", lambda r: puts.append(r.url) if r.method == "PUT" and "sabk0102/batch" in r.url else None)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.checkAll(false); for (const r of {idx}) g.checkRow(r, true); }}"); sa.wait_for_timeout(800)
    n = sa.evaluate("() => Grids.getActiveGrid().getCheckedRows().length")
    if n != len(idx):
        raise Stop(f"체크 {n}줄 ≠ 고른 {len(idx)}줄")
    sa.locator("button#Trans").filter(visible=True).first.evaluate("e => e.click()"); sa.wait_for_timeout(2000)
    f = sa.locator("span.fakeinput", has_text="거래처코드, 거래처명으로 검색").filter(visible=True)
    if f.count() != 2:
        raise Stop(f"코드변환 창 거래처 칸 {f.count()}개(2개여야 함)")
    f.nth(1).click(); sa.wait_for_timeout(600)   # 둘째 = 변경후
    sa.keyboard.insert_text(code); sa.wait_for_timeout(1200)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)   # 첫 Enter = 추천 목록(취소(esc)/확인(enter)) 뜸
    if sa.evaluate("() => document.activeElement.id") != "fromto_trade_line":
        foot(sa, "취소"); raise Stop("추천 목록이 안 뜸 — 취소하고 멈춤")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)   # 둘째 Enter = 목록 첫 줄 고름(사용자 시연과 같음)
    if acct:   # 계정과목 변경후 칸(창 둘째 '계정과목코드' 칸), 거래처와 같은 Enter 두 번
        fa = sa.locator("span.fakeinput", has_text="계정과목코드").filter(visible=True)
        if fa.count() < 2:
            foot(sa, "취소"); raise Stop(f"계정과목 칸 {fa.count()}개 — 취소하고 멈춤")
        fa.nth(1).click(); sa.wait_for_timeout(600)
        sa.keyboard.insert_text(acct[:3]); sa.wait_for_timeout(1200)
        sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
        sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
    t, bs = popup(sa)
    if not t:
        foot(sa, "확인"); sa.wait_for_timeout(1500)
        t, bs = popup(sa)
    if puts:
        raise Stop("확인창 전에 저장 요청이 나감 — 사람 확인(재조회 필요)")
    m = re.search(r"거래처\s*:\s*(\S+)\s*->\s*(\d+)\.(\S+)", t)
    print(f"  확인창: {' '.join(t.split())}")
    ma = re.search(r"계정\S*\s*:\s*(\S+)\s*->\s*(\d+)", t)
    bad_a = (not ma or not ma.group(2).startswith(acct[:3])) if acct else ("계정" in t)
    if not m or not code_eq(m.group(2), code) or m.group(1) != "전체" or bad_a or "확인" not in bs:
        if "취소" in bs: bs["취소"].evaluate("e => e.click()"); sa.wait_for_timeout(800)
        foot(sa, "취소")
        raise Stop("확인창 내용이 예상과 다름 — 취소하고 멈춤")
    bs["확인"].evaluate("e => e.click()"); sa.wait_for_timeout(3000)
    for _ in range(3):   # 완료 알림
        if sa.locator(".WSC_LUXDialog:visible, .WSC_LUXAlert:visible").count():
            ok_click(sa); sa.wait_for_timeout(1000)
    return len(puts), m.group(3)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", required=True); ap.add_argument("--trade", required=True)
    ap.add_argument("--acct", default=""); ap.add_argument("--remark", default=""); ap.add_argument("--name", default="")
    ap.add_argument("--blank", action="store_true"); ap.add_argument("--side", choices=list(SIDE))
    ap.add_argument("--from", dest="fr", default="0101"); ap.add_argument("--to", default=datetime.date.today().strftime("%m%d"))
    ap.add_argument("--expect", type=int); ap.add_argument("--apply", action="store_true")
    ap.add_argument("--keys", help="전표 목록 json [[YYYYMMDD, 전표번호], ...] — 이 전표들 줄만")
    ap.add_argument("--to-acct", default="", help="계정도 바꿈(5자리, 예 25900) — 창 계정과목 변경후 칸")
    a = ap.parse_args()
    import json
    a.keys = {(int(d), str(n)) for d, n in json.load(open(a.keys, encoding="utf-8"))} if a.keys else None
    if not (a.remark or a.name or a.blank or a.side or a.keys):
        raise Stop("계정 말고 조건(--remark/--name/--blank/--side)이 하나 이상 있어야 함")
    W.FIRM = a.firm
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        sa = W.open_slip(c); sa.bring_to_front()
        rows = W.show_period(sa, a.fr, a.to)
        idx = pick(rows, a)
        print(f"고른 줄 {len(idx)} (기간 {a.fr}~{a.to}, 전체 {len(rows)})")
        for i in idx:
            g = rows[i]
            print(f"  {g['da_date']}-{g['no_acct']} {g.get('cd_acctit')} 지금 거래처 '{g.get('nm_trade') or ''}'({str(g.get('cd_trade') or '').strip()[-5:]}) | {g.get('nm_remark')}")
        if a.expect is not None and len(idx) != a.expect:
            raise Stop(f"고른 줄 {len(idx)} ≠ --expect {a.expect}")
        if not idx:
            raise Stop("고른 줄 없음")
        if not a.apply:
            print("끝 (미리보기 — 쓰기 없음)"); return
        before = snap(rows); keys = {(rows[i]["da_date"], rows[i]["no_acct"], rows[i].get("sq_acttax2")) for i in idx}
        n_put, nm = convert(sa, idx, a.trade, a.to_acct)
        after = snap(W.show_period(sa, a.fr, a.to))
        bad_t = [k for k in keys if not code_eq(after.get(k, ("",))[0], a.trade)]
        other = [k for k in set(before) | set(after) if k not in keys and before.get(k) != after.get(k)]
        exp = lambda k: (before[k][2:] if not a.to_acct else (a.to_acct,) + before[k][3:])
        same_else = [k for k in keys if after.get(k) and after[k][2:] != exp(k)]
        print(f"  저장 요청 PUT {n_put}건 | 새 거래처 '{nm}'")
        print(f"  재조회: 고른 {len(keys)}줄 중 새 코드 아님 {len(bad_t)} / 계정·금액·적요 바뀜 {len(same_else)} / 다른 줄 바뀜 {len(other)}")
        if bad_t or other or same_else:
            raise Stop(f"재조회가 예상과 다름 — 사람 확인 {bad_t[:3]} {other[:3]} {same_else[:3]}")
    print("끝 (실제 바꿈, 재조회 같음)")


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        print(f"멈춤 — {e}"); sys.exit(1)
