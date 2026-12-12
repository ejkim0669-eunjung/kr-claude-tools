# -*- coding: utf-8 -*-
"""도화기술 급여 전표 연구원 급여(80900) 고치기 — 일반전표입력(SABK0102), 사용자 '실제 수정' 2026-12-07.
기준(1~9월 증명): 80900 = 김동민 급여대장 지급액계, 80200 합 = 지급액계 총합 − 김동민.
줄은 지우지 않는다: B줄(1번) = 80900 김동민 지급액계, A줄(0번 80200) = A + B(전) − 김동민. 차변 합 그대로.
사용: python -I gl_fix.py 11  (또는 10). 칸마다 편집칸 값이 지금 값과 같을 때만 쓰고, 저장 요청·그리드 값으로 확인. Esc 안 씀."""
import sys, os, json
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from gl_day import show_day
sys.stdout.reconfigure(encoding="utf-8")
M = int(sys.argv[1])
MD = {10: "1023", 11: "1125"}[M]
KIM_TRADE = "0000000143"   # 김동민 — 1~10월 80900 줄의 거래처 코드
pay = json.load(open(os.path.join(HERE, "급여_10_11.json"), encoding="utf-8"))[str(M)]
TOT, KIM = sum(x["지급액계"] for x in pay.values()), pay["김동민"]["지급액계"]
LOG = open(os.path.join(HERE, f"수정기록_{M}월.txt"), "a", encoding="utf-8")


def log(s, secret=""):
    print(s, flush=True); LOG.write(s + (" " + secret if secret else "") + "\n"); LOG.flush()


def row(sa, i):
    return sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")


def dialogs(sa):
    return [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]


def edit(sa, i, col, old, new, sent):
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: '{col}'}}); }}"); sa.wait_for_timeout(700)
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(700)
    el = sa.evaluate("() => { const e = document.activeElement; return {tag: e.tagName, v: e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null}; }")
    if el["tag"] != "INPUT" or str(el["v"] or "").replace(",", "").strip() != str(old):
        sa.evaluate("() => Grids.getActiveGrid().cancel()")
        raise SystemExit(f"{i}번 줄 {col} 편집칸 값이 지금 값과 다름 — 아무것도 안 쓰고 멈춤")
    sa.evaluate("() => document.activeElement.select()")
    sa.keyboard.press("Backspace"); sa.keyboard.insert_text(str(new)); sa.wait_for_timeout(1500)
    n0 = len(sent)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    d = dialogs(sa)
    if d:
        raise SystemExit(f"창이 뜸 {d} — 멈춤 (사람 확인)")
    return sent[n0:]


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0102" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
    assert len(sa) == 1
    sa = sa[0]
    sent = []
    sa.on("request", lambda r: sent.append(f"{r.method} {r.url.split('?')[0].split('/smarta/')[-1]}") if r.method in ("POST", "PUT", "DELETE") and "/smarta/" in r.url else None)
    rows = show_day(sa, MD)
    A, B = rows[0], rows[1]
    cha = [r for r in rows if r.get("nm_remark") == "급여등지급" and str(r.get("ty_gubn")) == "3"]
    if not (A["cd_acctit"] == "80200" and A["no_acct"] == B["no_acct"] and B["nm_remark"] == "급여등지급"
            and sum(int(r["mn_bungae1"] or 0) for r in cha) == TOT):
        raise SystemExit("전표 모양이 조회 때와 다름 (줄·차변 합) — 멈춤")
    a0, b0 = int(A["mn_bungae1"]), int(B["mn_bungae1"])
    a1 = a0 + b0 - KIM
    assert a1 > 0
    log(f"[{M}월 {MD}] 시작 — A줄 80200 {len(str(a0))}→{len(str(a1))}자리, B줄 {B['cd_acctit']}→80900 김동민 {len(str(KIM))}자리",
        secret=f"(A {a0}→{a1}, B {b0}→{KIM})")
    if B["cd_acctit"] == "80200":
        log(f"  B 계정: {edit(sa, 1, 'cd_acctit', '80200', '809', sent)}")
        r = row(sa, 1)
        if r["cd_acctit"] != "80900":
            raise SystemExit(f"B 계정이 {r['cd_acctit']} {r['nm_acctit']} — 멈춤")
    elif B["cd_acctit"] != "80900":
        raise SystemExit("B줄이 80200/80900 아님 — 멈춤")
    r = row(sa, 1)
    if r.get("cd_trade") != KIM_TRADE:
        log(f"  B 거래처: {edit(sa, 1, 'cd_trade', r.get('cd_trade') or '', KIM_TRADE, sent)}")
        r = row(sa, 1)
        if r.get("cd_trade") != KIM_TRADE or "김동민" not in (r.get("nm_trade") or ""):
            raise SystemExit(f"B 거래처가 {r.get('cd_trade')} {r.get('nm_trade')} — 멈춤")
    if int(r["mn_bungae1"] or 0) != KIM:
        log(f"  B 금액: {edit(sa, 1, 'mn_bungae1', int(r['mn_bungae1']), KIM, sent)}")
    log(f"  A 금액: {edit(sa, 0, 'mn_bungae1', a0, a1, sent)}")
    # 다시 조회해서 확인
    rows = show_day(sa, MD)
    cha = [r for r in rows if r.get("nm_remark") == "급여등지급" and str(r.get("ty_gubn")) == "3"]
    s802 = sum(int(r["mn_bungae1"] or 0) for r in cha if r["cd_acctit"] == "80200")
    r809 = [r for r in cha if r["cd_acctit"] == "80900"]
    ok = len(r809) == 1 and int(r809[0]["mn_bungae1"]) == KIM and r809[0].get("cd_trade") == KIM_TRADE and s802 == TOT - KIM
    dae = sum(int(r["mn_bungae2"] or 0) for r in rows if r.get("no_acct") == A["no_acct"])
    chs = sum(int(r["mn_bungae1"] or 0) for r in rows if r.get("no_acct") == A["no_acct"])
    log(f"  재조회: 80900 1줄=김동민 지급액계 {ok}, 80200 합=총합−김동민 {s802 == TOT - KIM}, 전표 차대 같음 {dae == chs}, 차변줄 {len(cha)}")
    log(f"  보낸 쓰기 요청: {sent}")
