# -*- coding: utf-8 -*-
"""명령: "급여·사업소득 전표 미지급 인명별 코드" (2026-12-22 사용자 지정)
회계전표처리로 보낸 급여(근로)·사업소득 일반전표의 대변 미지급금(253)·미지급비용(262) 한 줄(거래처 빈칸)을
★전월 같은 전표가 사람별 거래처로 나뉘어 있을 때만★ 그 달 급여자료입력(차인지급액)/사업소득자료입력(차인액)대로 사람별로 나눈다.
사람 코드 = 전월(없으면 1월~) 일반전표 같은 계정 줄의 거래처 이름 → 코드 하나. 못 정하면 멈춤.
줄 금액 ≠ 사람별 합이면 멈춤(예: 한 사람은 선급금으로 빠지는 달 — 사람이 정함).
사용: python -I wehago_paycode_axtax.py --firm 에이블투앤티포 --date 20261230 --gwisok 2026-12 [--kind 근로|사업] [--fg 2] [--apply]
      --selftest
쓰기 = wehago_slip_trade_axtax.split(줄 나누기)·verify(재조회). 신고 자료(급여·사업소득자료)는 읽기만."""
import sys, os, json, time, argparse, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # python -I 는 스크립트 폴더를 안 넣음
sys.stdout.reconfigure(encoding="utf-8")
T0 = time.time()
REMARK = {"근로": "급여등지급", "사업": "사업소득 등 지급"}   # 회계전표처리가 넣는 대변 적요
ACCTS = ("25300", "26200")


def say(s):
    print(f"[{time.time() - T0:5.0f}초] {s}", flush=True)


def plan(G, date, kind, people):
    """G: 일반전표(전월~그날), people: [(이름key, 금액)].
    → (줄 번호, [(이름, 코드, 금액)], None) 또는 (None, None, 멈춤/할 일 없음 글자)."""
    from wehago_slip_trade_axtax import key, amt, blank, ORG
    hit = [i for i, r in enumerate(G) if str(r.get("da_date")) == date and str(r.get("ty_gubn")) == "4"
           and r.get("cd_acctit") in ACCTS and r.get("nm_remark") == REMARK[kind]]
    if len(hit) != 1:
        return None, None, f"{date} 대변 미지급 '{REMARK[kind]}' 줄 {len(hit)}개 — 하나가 아님"
    i = hit[0]; r = G[i]
    if not blank(r):
        return None, None, "그 줄에 이미 거래처 있음 — 할 일 없음"
    pm = f"{int(date[:4]) - (date[4:6] == '01')}{(int(date[4:6]) - 2) % 12 + 1:02d}"
    same = lambda g: str(g.get("ty_gubn")) == "4" and g.get("cd_acctit") == r["cd_acctit"] and not blank(g) and not ORG.search(str(g.get("nm_trade")))
    prev = collections.Counter((g["da_date"], str(g["no_acct"])) for g in G if str(g.get("da_date", "")).startswith(pm) and same(g)
                               and (kind == "사업" and "사업소득" in str(g.get("nm_remark")) or kind == "근로" and "급여" in str(g.get("nm_remark"))))
    if not prev or max(prev.values()) < 2:
        return None, None, f"전월({pm}) 같은 전표가 사람별로 안 나뉨 — 할 일 없음"
    codes = collections.defaultdict(set)
    for g in G:
        if same(g): codes[key(g.get("nm_trade"))].add(str(g["cd_trade"]).strip())
    ppl, bad = [], []
    for n, v in people:
        if not v: continue
        cs = codes.get(n, set())
        if len(cs) == 1: ppl.append((n, next(iter(cs)), v))
        else: bad.append(f"{n} 코드 {len(cs)}개")
    if bad:
        return None, None, "사람 코드 못 정함: " + "; ".join(bad) + " — 새 사람이면 거래처 등록 뒤"
    if sum(v for *_, v in ppl) != amt(r):
        return None, None, f"줄 금액 ≠ 사람별 합({len(ppl)}명) — 사람 확인(선급금 상계 등)"
    if len(ppl) < 2:
        return None, None, "한 사람뿐 — 나눌 것 없음(거래처만 넣을 일이면 사람이)"
    return i, ppl, None


def read_people(c, firm, kind, gwisok, date, fg):
    from wehago_slip_trade_axtax import key, read_swbu
    if kind == "사업":
        _, W12 = read_swbu(c, firm, False)
        agg = collections.OrderedDict()
        for n, e, v in W12.get(date, []): agg[n] = agg.get(n, 0) + v
        return list(agg.items())
    import wehago_research_salary_axtax as W
    W.FG = fg
    y, m = map(int, gwisok.split("-"))
    pay = W.read_pay(c, y, m, date)
    return [(key(n), int(d.get("차인지급액") or 0)) for n, d in pay.items()]


def selftest():
    G = [dict(da_date=20261130, no_acct=7, ty_gubn="4", cd_acctit="25300", cd_trade="0000000350", nm_trade="갑", nm_remark="급여등지급", mn_bungae2=10),
         dict(da_date=20261130, no_acct=7, ty_gubn="4", cd_acctit="25300", cd_trade="0000000344", nm_trade="을", nm_remark="급여", mn_bungae2=20),
         dict(da_date=20261230, no_acct=1, ty_gubn="4", cd_acctit="25300", cd_trade="          ", nm_trade="", nm_remark="급여등지급", mn_bungae2=35)]
    i, ppl, why = plan(G, "20261230", "근로", [("갑", 15), ("을", 20), ("병", 0)])
    assert (i, ppl, why) == (2, [("갑", "0000000350", 15), ("을", "0000000344", 20)], None), (i, ppl, why)
    assert "합" in plan(G, "20261230", "근로", [("갑", 15), ("을", 21)])[2]
    assert "코드" in plan(G, "20261230", "근로", [("갑", 15), ("정", 20)])[2]
    assert "안 나뉨" in plan(G[1:], "20261230", "근로", [("갑", 15), ("을", 20)])[2]
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm"); ap.add_argument("--date"); ap.add_argument("--gwisok"); ap.add_argument("--kind", default="근로", choices=("근로", "사업"))
    ap.add_argument("--fg", default="2"); ap.add_argument("--apply", action="store_true"); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest: return selftest()
    if a.firm in ("플레이모도클럽", "플레이모도클럽 정자점"): raise SystemExit("제외 거래처")
    from playwright.sync_api import sync_playwright
    import wehago_research_salary_axtax as W, wehago_slip_trade_axtax as ST
    from axtax_common import CDP
    W.FIRM = a.firm
    with sync_playwright() as pw:
        c = pw.chromium.connect_over_cdp(CDP).contexts[0]
        people = read_people(c, a.firm, a.kind, a.gwisok, a.date, a.fg)
        say(f"{a.kind} 자료 {len(people)}명 (차인 0 원 사람 빼고 {sum(1 for _, v in people if v)}명)")
        sa = W.open_slip(c)
        G = W.show_period(sa, "0101", a.date[4:])
        if not G: sa.wait_for_timeout(2000); G = W.show_period(sa, "0101", a.date[4:])
        if not G: raise SystemExit("일반전표 0줄 — 조회 실패, 멈춤")
        i, ppl, why = plan(G, a.date, a.kind, people)
        if why:
            say(f"[멈춤/끝] {why}"); return
        say(f"[나누기] {a.date} 전표 {G[i]['no_acct']} 계정 {G[i]['cd_acctit']} 한 줄 → {len(ppl)}명 (합 같음, 코드 모두 정함)")
        if not a.apply:
            say("[미리보기] 쓰지 않음 — 실제는 --apply"); return
        try:
            ST.split(sa, i, G[i], ppl, acct=G[i]["cd_acctit"][:3])
        except W.Stop as e:
            say(f"[멈춤] {e} — 넣은 데까지는 저장됨, 사람 확인")
        sa.wait_for_timeout(1500)
        G1 = W.show_period(sa, "0101", a.date[4:])
        if not G1: sa.wait_for_timeout(2000); G1 = W.show_period(sa, "0101", a.date[4:])
        os.makedirs(os.path.join(ST.OUT), exist_ok=True)
        json.dump(G1, open(os.path.join(ST.OUT, f"{a.firm}_인명코드_{a.date}_후.json"), "w", encoding="utf-8"), ensure_ascii=False)
        bad = ST.verify(G, G1, [dict(kind="나누기", i=i, people=ppl)])
        say("[재조회] " + ("같음 — 사람별 거래처·금액, 전표 차대, 다른 전표 그대로" if not bad else f"다름 {[b[1] for b in bad]}"))
        say(f"[시간] 전체 {time.time() - T0:.0f}초")


if __name__ == "__main__":
    main()
