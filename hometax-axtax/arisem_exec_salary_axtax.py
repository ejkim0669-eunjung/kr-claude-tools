# -*- coding: utf-8 -*-
"""명령: "아리씨엠 임원급여 분류" (2026-12-24 사용자 지정, 화면지도 섹션 33-4)
급여 전표(적요 '급여등지급')의 80200 직원급여에 섞인 박준석 급여를 80100 임원급여/박준석 줄로 나눈다.
  80100/박준석 = 급여대장 지급액계, 80200 = 원래 − 박준석. 80200 이 박준석 몫뿐이면 계정·거래처만 바꾼다.
  대변·연구원(80400)·지원금 대체 줄은 안 건드린다. 전표 차변 합은 그대로.
★새 달은 "연구원 급여 분개"·지원금 대체를 먼저 — 80100 이 있으면 그 스크립트가 '모르는 계정' 으로 멈춘다.
사용: python -I arisem_exec_salary_axtax.py --month 2026-01~12            미리보기(읽기만)
      ... --month 2026-01~12 --apply     실제 수정(★사람이 '실제 수정' 한 뒤) → 재조회 대조
      ... --reuse                        급여대장을 다시 안 받고 앞에 읽은 값 사용(달마다 약 20초 줄어듦)
      ... --selftest                     판단 규칙(브라우저 없이)
금액은 화면에 자릿수만."""
import argparse
import calendar
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as rs

FIRM, NAME, CODE = "아리씨엠", "박준석", "0000000119"   # 거래처 코드 = 2026년 급여 전표 대변 줄
EXEC, EXEC_IN = "80100", "801"
CACHE = os.path.join(rs.OUT, "임원분류_급여_2026.json")   # {월: {구분: {이름: {항목: 금액}}}}
FGS = {1: ("2", "5")}   # 1월은 급여(2) 말고 인센티브(5) 전표가 따로 있음 — 나머지 달은 급여(2)만


def amt(r, k="mn_bungae1"):
    return int(r.get(k) or 0)


def plan(rows, idx, want):
    """idx = 한 급여 전표의 80200·80100 차변 줄. → (상태, 할 일[(줄, 칸, 지금, 새 값)], 설명)"""
    ex = [i for i in idx if rows[i]["cd_acctit"] == EXEC]
    st = [i for i in idx if rows[i]["cd_acctit"] == "80200"]
    if ex:
        if len(ex) == 1 and rows[ex[0]].get("cd_trade") == CODE and amt(rows[ex[0]]) == want:
            return "같음", [], "80100/박준석 = 지급액계"
        return "멈춤", [], f"80100 줄 {len(ex)}개가 박준석 지급액계와 다름 — 사람 확인"
    full = [i for i in st if amt(rows[i]) == want]
    if full:
        i = full[0]
        return "고침", [(i, "cd_acctit", "80200", EXEC_IN), (i, "cd_trade", rows[i].get("cd_trade") or "", CODE)], "80200 줄 전부 박준석 몫 — 계정만 바꿈"
    big = [i for i in st if amt(rows[i]) > want]
    if not big:
        return "멈춤", [], "80200 에서 박준석 급여를 뺄 만큼 금액이 안 됨 — 사람 확인"
    i = big[0]
    return "고침", [(i, "mn_bungae1", amt(rows[i]), amt(rows[i]) - want), (None, "insert", CODE, want)], "80200 에서 빼고 80100 줄 넣기"


def selftest():
    def R(a, v, t=None):
        return {"cd_acctit": a, "mn_bungae1": v, "cd_trade": t}
    assert plan([R("80200", 100)], [0], 60)[1] == [(0, "mn_bungae1", 100, 40), (None, "insert", CODE, 60)]
    assert plan([R("80200", 60)], [0], 60)[1] == [(0, "cd_acctit", "80200", "801"), (0, "cd_trade", "", CODE)]
    assert plan([R("80100", 60, CODE), R("80200", 40)], [0, 1], 60)[0] == "같음"
    assert plan([R("80100", 50, CODE), R("80200", 50)], [0, 1], 60)[0] == "멈춤"
    assert plan([R("80200", 50)], [0], 60)[0] == "멈춤"
    assert plan([R("80200", 90), R("80200", 10)], [0, 1], 60)[1][0] == (0, "mn_bungae1", 90, 30)
    print("selftest 통과 (6가지)")


def slips(rows, y, m):
    """그 달 급여 전표 중 박준석 대변 줄이 있는 것 → [(MMDD, 전표번호)]"""
    ks = {(str(r["da_date"]), r["no_acct"]) for r in rows
          if r.get("nm_remark") == rs.REMARK and str(r.get("da_date") or "").startswith(f"{y}{m:02d}")
          and str(r.get("ty_gubn")) == "4" and r.get("cd_trade") == CODE}
    return [(d[4:], no) for d, no in sorted(ks)]


def of(rows, md, no):
    return [i for i, r in enumerate(rows) if str(r.get("da_date"))[4:] == md and r.get("no_acct") == no]


def debit(rows, g, accts=("80100", "80200")):
    return [i for i in g if str(rows[i]["ty_gubn"]) == "3" and rows[i]["cd_acctit"] in accts]


def others(rows, g):
    """안 건드려야 하는 줄 — 고치기 앞뒤로 똑같아야 한다."""
    keep = set(g) - set(debit(rows, g))
    return sorted((str(rows[i]["ty_gubn"]), rows[i]["cd_acctit"], rows[i].get("cd_trade") or "", amt(rows[i]), amt(rows[i], "mn_bungae2")) for i in keep)


def want_of(rows, g, pays):
    """전표 급여 차변(80100·80200·80400, 대체 줄 빼고) 합 = 지급액계 총합인 급여 구분에서 박준석 지급액계."""
    s = sum(amt(rows[i]) for i in debit(rows, g, ("80100", "80200", "80400")) if "대체" not in str(rows[i].get("nm_remark") or ""))
    hit = [p for p in pays.values() if NAME in p and sum(x["지급액계"] for x in p.values()) == s]
    if len(hit) != 1:
        raise rs.Stop(f"전표 급여 합과 같은 급여대장 {len(hit)}개 — 사람 확인")
    return hit[0][NAME]["지급액계"]


def apply_one(sa, md, no, want):
    rows = rs.show_period(sa, md, md)
    g = of(rows, md, no); before, tot = others(rows, g), sum(amt(rows[i]) for i in g)
    st, todo, why = plan(rows, debit(rows, g), want)
    if st != "고침":
        raise rs.Stop(f"다시 띄우니 {st} — {why}")
    for i, col, old, new in todo:
        if col != "insert":
            rs.edit(sa, i, col, old, new)
            continue
        rows = rs.show_period(sa, md, md)
        g = of(rows, md, no)
        ds = [i for i in debit(rows, g, ("80200", "80400")) if "대체" not in str(rows[i].get("nm_remark") or "")]
        rs.insert_line(sa, rows, ds, CODE, want, acct_in=EXEC_IN)
    rows = rs.show_period(sa, md, md)
    g = of(rows, md, no)
    ok = (plan(rows, debit(rows, g), want)[0] == "같음" and others(rows, g) == before
          and sum(amt(rows[i]) for i in g) == tot == sum(amt(rows[i], "mn_bungae2") for i in g))
    names = {rows[i]["nm_acctit"] for i in g if rows[i]["cd_acctit"] == EXEC}
    if not ok or names != {"임원급여"}:
        raise rs.Stop(f"{md}-{no} 재조회가 기준과 다름(80100 이름 {names}) — 사람 확인")
    rs.say(f"  {md}-{no} 고침 → 재조회 같음 · 차대 같음 · 다른 줄 그대로")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM 또는 YYYY-MM~MM")
    ap.add_argument("--apply", action="store_true", help="실제 수정 (사람이 '실제 수정' 한 뒤에만)")
    ap.add_argument("--reuse", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.month:
        return ap.error("--month 필요")
    rs.FIRM = FIRM
    months = rs.months_of(a.month)
    cache = json.load(open(CACHE, encoding="utf-8")) if os.path.exists(CACHE) else {}
    with rs.sync_playwright() as p:
        c = p.chromium.connect_over_cdp(rs.CDP).contexts[0]
        sa = rs.open_slip(c)
        if not a.reuse:
            for y, m in months:
                cache[f"{y}-{m:02d}"] = {}
                for fg in FGS.get(m, ("2",)):
                    rs.FG = fg
                    cache[f"{y}-{m:02d}"][fg] = rs.read_pay(c, y, m, None)
            with open(CACHE, "w", encoding="utf-8") as f:
                json.dump(cache, f, ensure_ascii=False)
        sa.bring_to_front()
        y = months[0][0]
        rows = rs.show_period(sa, f"{months[0][1]:02d}01", f"{months[-1][1]:02d}{calendar.monthrange(*months[-1])[1]}")
        for y, m in months:
            ks = slips(rows, y, m)
            if not ks:
                rs.say(f"{m}월 급여 전표 없음")
            for md, no in ks:
                g = of(rows, md, no)
                try:
                    want = want_of(rows, g, cache.get(f"{y}-{m:02d}", {}))
                    st, todo, why = plan(rows, debit(rows, g), want)
                except rs.Stop as e:
                    st, todo, why = "멈춤", [], str(e)
                note = "" if debit(rows, g, ("80400",)) else " ★연구원 80400 줄이 아직 없음"
                rs.say(f"{md}-{no} {st} — {why}{note}")
                for i, col, old, new in todo:
                    rs.say(f"    80200 {rs.d(old)} → {rs.d(new)}" if col == "mn_bungae1" else
                           f"    넣을 줄: 80100 임원급여 / {NAME} / {rs.d(new)}" if col == "insert" else f"    {col}: {old or '빈칸'} → {new}")
                if a.apply and st == "고침" and note:
                    raise rs.Stop(f"{md}-{no}{note} — 먼저 '연구원 급여 분개'")
                if a.apply and st == "고침":
                    apply_one(sa, md, no, want)
                elif a.apply and st == "멈춤":
                    raise rs.Stop(f"{md}-{no} — 여기서 그만")


if __name__ == "__main__":
    try:
        main()
    except rs.Stop as e:
        sys.exit(f"멈춤: {e}")
