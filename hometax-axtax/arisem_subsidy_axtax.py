# -*- coding: utf-8 -*-
"""명령: "아리씨엠 연구원 급여 지원금 대체" (2026-12-09 사용자 지정, 화면지도 섹션 33-3)
급여 전표(적요 '급여등지급') 안에 국고보조 대체 두 줄을 넣는다 — 6~9월과 같은 모양:
    차 80500 연구원급여(국고보조) / (사)한국산업기술진흥협회   +정액
    차 80400 연구원 급여        / 서원석                    −정액
  적요 둘 다 '서원석 연구개발인건비 지원금대체'. 합이 0 이라 전표 차대는 그대로.
정액 = 그 해 이미 들어간 대체액(2026 6~9월 네 달 모두 같은 값). 값이 여럿이면 멈춘다.
★줄 위치는 마지막 차변 줄 다음(6~9월은 전표 맨 끝) — 회계는 같고 보이는 순서만 다르다.
사용: python -I arisem_subsidy_axtax.py --month 2026-10~11          미리보기(읽기만)
      python -I arisem_subsidy_axtax.py --month 2026-11 --apply     실제 넣기(사람이 '실제 추가' 한 뒤)
      python -I arisem_subsidy_axtax.py --selftest                  판단 규칙(브라우저 없이)
"""
import argparse
import calendar
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as rs

# ★이 스크립트는 대체 줄을 **봐야** 한다 → pay_slip 이 적요 '대체' 줄을 빼지 않게 끈다.
#   안 끄면 이미 넣은 달도 '대체 줄 없음'으로 보여 두 줄을 또 넣는다(2026-12-09 미리보기에서 걸림).
rs.SKIP_REMARK = {}

sys.stdout.reconfigure(encoding="utf-8")
FIRM = "아리씨엠"
SUB_ACCT, SUB_IN = "80500", "805"
ASSOC = "0000000430"            # (사)한국산업기술진흥협회
SUB_REMARK = "서원석 연구개발인건비 지원금대체"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "연구원분개")
T0 = time.time()


def log(s):
    print(f"[{time.time() - T0:4.0f}초] {s}", flush=True)


def n(v):
    s = str(v or "").replace(",", "")
    return int(s) if s.lstrip("-").isdigit() else 0


# ---------- 판단 (브라우저 없음) ----------
def subsidy_amount(rows):
    """그 해 이미 들어간 대체액(절대값). 네 달 모두 같아야 한다."""
    vals = {abs(n(r.get("mn_bungae1"))) for r in rows
            if str(r.get("cd_acctit") or "") == SUB_ACCT and "대체" in str(r.get("nm_remark") or "")}
    vals.discard(0)
    if len(vals) != 1:
        raise rs.Stop(f"이미 들어간 대체액이 {len(vals)}가지 — 금액을 사람이 정해야 함")
    return vals.pop()


def plan_sub(rows, idx, amt, res_code, res_in):
    """idx=급여 전표 차변 줄 번호들. → (상태, 넣을 줄[(계정입력값, 거래처, 금액)], 설명).
    상태: 같음(대체 줄 이미 있음) / 넣기 / 멈춤"""
    had = [i for i in idx if "대체" in str(rows[i].get("nm_remark") or "")]
    if had:
        got = {abs(n(rows[i].get("mn_bungae1"))) for i in had}
        return "같음", [], f"대체 줄 {len(had)}개 이미 있음(금액 {len(got)}가지)"
    mine = [i for i in idx if str(rows[i].get("cd_acctit") or "") == rs.ACCT]
    if len(mine) != 1:
        return "멈춤", [], f"연구원 계정 {rs.ACCT} 줄이 {len(mine)}개 — 먼저 '연구원 급여 분개'"
    if rows[mine[0]].get("cd_trade") != res_code:
        return "멈춤", [], f"{rs.ACCT} 줄 거래처가 {rows[mine[0]].get('cd_trade') or '빈칸'} — 먼저 '연구원 급여 분개'"
    if n(rows[mine[0]].get("mn_bungae1")) < amt:
        return "멈춤", [], f"{rs.ACCT} 금액이 대체액보다 적음 — 사람 확인"
    return "넣기", [(SUB_IN, ASSOC, amt), (res_in, res_code, -amt)], f"{rs.ACCT} 줄 {mine[0]} 뒤에 두 줄"


def selftest():
    def R(acct, amt, trade=None, remark="급여등지급"):
        return {"cd_acctit": acct, "mn_bungae1": amt, "cd_trade": trade, "nm_remark": remark}

    rs.ACCT, rs.ACCT_IN = "80400", "804"
    CODE = "0000000140"
    # 대체 줄이 이미 있는 달 → 같음
    rows = [R("80200", 100), R("80400", 50, CODE), R("80500", 20, ASSOC, SUB_REMARK),
            R("80400", -20, CODE, SUB_REMARK)]
    assert plan_sub(rows, [0, 1, 2, 3], 20, CODE, "804")[0] == "같음"
    # 대체 줄 없음 → 넣기 두 줄
    rows = [R("80200", 100), R("80400", 50, CODE)]
    st, todo, _ = plan_sub(rows, [0, 1], 20, CODE, "804")
    assert st == "넣기" and todo == [("805", ASSOC, 20), ("804", CODE, -20)], todo
    # 연구원 줄 거래처 빈칸 → 멈춤(먼저 연구원 급여 분개)
    assert plan_sub([R("80200", 100), R("80400", 50)], [0, 1], 20, CODE, "804")[0] == "멈춤"
    # 연구원 줄 없음 → 멈춤
    assert plan_sub([R("80200", 100), R("80200", 50)], [0, 1], 20, CODE, "804")[0] == "멈춤"
    # 연구원 금액 < 대체액 → 멈춤
    assert plan_sub([R("80200", 100), R("80400", 10, CODE)], [0, 1], 20, CODE, "804")[0] == "멈춤"
    # 대체액 읽기: 값이 하나여야 함
    assert subsidy_amount([R("80500", 20, ASSOC, SUB_REMARK), R("80500", -20, ASSOC, SUB_REMARK)]) == 20
    try:
        subsidy_amount([R("80500", 20, ASSOC, SUB_REMARK), R("80500", 30, ASSOC, SUB_REMARK)])
        raise AssertionError("두 가지면 멈춰야 함")
    except rs.Stop:
        pass
    # ★pay_slip 이 대체 줄을 빼면 이미 넣은 달을 또 넣는다 — 이 스크립트는 반드시 꺼 둔다
    assert rs.SKIP_REMARK == {}, "rs.SKIP_REMARK 를 비우지 않으면 대체 줄을 못 보고 두 줄을 또 넣는다"
    print("selftest 통과 (8가지)")


# ---------- 실제 ----------
def run_month(sa, y, m, amt, res_code, apply_):
    """한 달: 미리보기(→ apply 면 넣기·재조회). 돌려줌: 상태 글자."""
    last = calendar.monthrange(y, m)[1]
    rows = rs.show_period(sa, f"{m:02d}01", f"{m:02d}{last}")
    day, idx = rs.pay_slip(rows, y, m)
    log(f"급여 전표 {m:02d}-{day} 차변 {len(idx)}줄 {[rows[i].get('cd_acctit') for i in idx]}")
    st, todo, why = plan_sub(rows, idx, amt, res_code, rs.ACCT_IN)
    log(f"판단: {st} — {why}")
    for acct_in, code, v in todo:
        nm = "(사)한국산업기술진흥협회" if code == ASSOC else "서원석"
        log(f"  넣을 줄: 계정 {acct_in} / {nm} / {'음수 ' if v < 0 else ''}{len(str(abs(v)))}자리")
    if st != "넣기" or not apply_:
        return st

    for k, (acct_in, code, v) in enumerate(todo, 1):
        rows = rs.show_period(sa, day, day)   # 하루치만 — 줄 번호 다시 (day 는 pay_slip 이 준 MMDD)
        _, idx = rs.pay_slip(rows, y, m)
        rs.insert_line(sa, rows, idx, code, v, acct_in=acct_in, remark=SUB_REMARK)
        log(f"  넣음 {k}/{len(todo)}")

    rows = rs.show_period(sa, f"{m:02d}01", f"{m:02d}{last}")
    _, idx = rs.pay_slip(rows, y, m)
    st2, _, why2 = plan_sub(rows, idx, amt, res_code, rs.ACCT_IN)
    grp = [r for r in rows if r.get("no_acct") == rows[idx[0]]["no_acct"]
           and str(r.get("da_date", "")).startswith(f"{y}{m:02d}")]
    bal = sum(n(r.get("mn_bungae1")) for r in grp) - sum(n(r.get("mn_bungae2")) for r in grp)
    log(f"재조회: {st2} — {why2} | 전표 차대 같음 {bal == 0}")
    if st2 != "같음" or bal != 0:
        raise rs.Stop("넣은 뒤 재조회가 안 맞음 — 사람 확인")
    return f"{st}→{st2}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM 또는 YYYY-MM~MM")
    ap.add_argument("--apply", action="store_true", help="실제 넣기 (사람이 '실제 추가' 한 뒤에만)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.month:
        return ap.error("--month 필요")

    rs.FIRM = FIRM
    rs.ACCT, rs.ACCT_IN, rs.RESEARCHERS = rs.FIRMS[FIRM]
    if len(rs.RESEARCHERS) != 1:
        raise rs.Stop(f"연구원이 {len(rs.RESEARCHERS)}명 — 이 명령은 한 명(서원석)만")
    res_code = next(iter(rs.RESEARCHERS.values()))
    months = rs.months_of(a.month)
    log(f"{FIRM} {a.month} 지원금 대체 — {'실제 넣기' if a.apply else '미리보기(읽기만)'}")

    os.makedirs(OUT, exist_ok=True)
    from playwright.sync_api import sync_playwright
    done = {}
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        sa = rs.open_slip(c)
        year = months[0][0]
        rows = rs.show_period(sa, "0101", "1231")
        amt = subsidy_amount(rows)
        log(f"그 해 대체액: {len(str(amt))}자리 (6~9월과 같은 값)")
        for y, m in months:
            log(f"===== {y}-{m:02d}")
            try:
                done[m] = run_month(sa, y, m, amt, res_code, a.apply)
            except rs.Stop as e:
                done[m] = f"멈춤({e})"
                log(f"멈춤: {e}")
                if a.apply:
                    break
            time.sleep(2)

    log("요약: " + " / ".join(f"{m}월 {v}" for m, v in sorted(done.items())))
    path = os.path.join(OUT, f"지원금대체_{FIRM}_{a.month.replace('-', '')}_{time.strftime('%m%d_%H%M')}.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write(f"{FIRM} {a.month} 지원금 대체 ({'실제' if a.apply else '미리보기'})\n대체액 {amt}\n"
                + "\n".join(f"{m}월 {v}" for m, v in sorted(done.items())))
    log(f"결과 {path}")
    if not a.apply and any(v == "넣기" for v in done.values()):
        log("→ 넣을 것 있음. 사람이 '실제 추가' 하면 그 달만 --apply")


if __name__ == "__main__":
    try:
        main()
    except rs.Stop as e:
        sys.exit(f"멈춤: {e}")
