# -*- coding: utf-8 -*-
r"""고칠표대로 위하고 일반전표 '통장 지급' 전표 고치기 (2026-12-10 에이블투앤티포 전자세금계산서 6줄).
python -I wehago_slip_fix_axtax.py 고칠표.xlsx [--firm 에이블투앤티포]            미리보기(읽기만)
python -I wehago_slip_fix_axtax.py 고칠표.xlsx --apply [--max 1]                  ★쓰기(사람 '실제' 뒤)
- 고칠표(첫 시트, 2행부터): 날짜 YYYYMMDD · 전표 · 통장 금액 · 지금 차변 줄 · 바꿀 계정('10800 외상매출금') · 거래처 코드 · 거래처 ·
  차변 금액 · 지급수수료 줄 금액(비면 없음) · 근거 · 처리('고침'만 함).
- 전표 모양이 '대 예금 = 통장 금액 / 차 미지급금(25300, 거래처 빈칸) = 통장 금액' 두 줄일 때만 고침. 아니면 멈춤.
- 차변 줄: 계정 → 거래처 → 금액, 그다음 그 줄 앞에 지급수수료(83100) 줄 끼워 넣기(위하고가 미리 채운 차액이 수수료와 같을 때만).
- 고친 뒤 재조회해 전표가 고칠표와 같은지 대조. 부품: research_salary 의 open_slip·show_period·edit·insert_line.
"""
import sys, os, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
import wehago_research_salary_axtax as w

sys.stdout.reconfigure(encoding="utf-8")
TODAY = datetime.date.today()
FEE = "83100"


def amt(r):
    return int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)


def blank(v):
    return not str(v or "").strip()


def same_code(a, b):
    return str(a or "").strip().lstrip("0") == str(b or "").strip().lstrip("0")


def read_plan(path):
    out = []
    for r in openpyxl.load_workbook(path, data_only=True).worksheets[0].iter_rows(min_row=2, values_only=True):
        if not r[0] or r[10] != "고침":
            continue
        p = dict(date=int(str(r[0])), no=str(r[1]), bank=int(r[2]), cur=str(r[3]).split()[0], acct=str(r[4]).split()[0], trade=str(r[5] or "").strip(),
                 name=r[6], dr=int(r[7]), fee=int(r[8] or 0))
        assert p["dr"] + p["fee"] == p["bank"], f"{p['date']} {p['no']}: 차변+수수료 ≠ 통장"
        out.append(p)
    return out


def find(G, p):
    """그 날·그 전표 번호 줄들 → (예금 줄 위치, 상대 줄 위치). 출금(대 예금/차 상대) 또는 입금(차 예금/대 상대). 모양이 다르면 까닭."""
    idx = [i for i, g in enumerate(G) if g.get("da_date") == p["date"] and str(g.get("no_acct")) == p["no"]]
    if len(idx) != 2:
        return None, f"줄 {len(idx)}개(2개 아님)"
    b, m = (idx if G[idx[0]].get("cd_acctit") == "10300" else idx[::-1])
    gb, gm = G[b], G[m]
    if not (gb.get("cd_acctit") == "10300" and str(gb.get("ty_gubn")) in "34" and amt(gb) == p["bank"]):
        return None, "예금 줄 모양 다름"
    p["side"] = "4" if str(gb.get("ty_gubn")) == "3" else "3"   # 상대 줄 구분
    if p["fee"] and p["side"] != "3":
        return None, "수수료 줄은 출금 전표만"
    if not (gm.get("cd_acctit") == p["cur"] and str(gm.get("ty_gubn")) == p["side"] and amt(gm) in (p["bank"], p["dr"]) and (blank(gm.get("cd_trade")) or not p["trade"] or same_code(gm.get("cd_trade"), p["trade"]))):   # 거래처 코드 비우면 거래처는 보지도 바꾸지도 않음
        if gm.get("cd_acctit") == p["acct"] and str(gm.get("cd_trade") or "").strip() == p["trade"] and amt(gm) == p["dr"]:
            return None, "이미 고쳐짐"
        return None, "상대 줄이 고칠표의 지금 계정·거래처 빈칸·통장 금액이 아님"
    if m != b + 1:
        return None, "차변 줄이 예금 줄 바로 다음이 아님"
    return (b, m), None


def check(G, p):
    """고친 뒤 모양: 예금 줄 + 지급수수료 줄(있으면) + 차변 줄."""
    L = [g for g in G if g.get("da_date") == p["date"] and str(g.get("no_acct")) == p["no"]]
    dr = [g for g in L if g.get("cd_acctit") == p["acct"] and str(g.get("ty_gubn")) == p["side"]]
    fee = [g for g in L if g.get("cd_acctit") == FEE and str(g.get("ty_gubn")) == "3"]
    return (len(L) == 2 + bool(p["fee"]) and len(dr) == 1 and amt(dr[0]) == p["dr"] and (not p["trade"] or same_code(dr[0].get("cd_trade"), p["trade"]))
            and (not p["fee"] or (len(fee) == 1 and amt(fee[0]) == p["fee"])))


def fix_one(sa, G, p, pos):
    b, m = pos
    if p["acct"] != p["cur"]:
        w.edit(sa, m, "cd_acctit", p["cur"], p["acct"][:3])
    if p["trade"] and not same_code(G[m].get("cd_trade"), p["trade"]):
        w.edit(sa, m, "cd_trade", "", p["trade"])
    if amt(G[m]) != p["dr"]:   # 이미 차변 금액만 고쳐 둔 전표(수수료 줄 없음)는 건너뜀 — 2026-12-11 에이블 10/20 12번
        w.edit(sa, m, "mn_bungae1", amt(G[m]), p["dr"])   # 수수료 있는 출금 전표만(find 에서 막음)
    if p["fee"]:
        G = w.show_period(sa, "0101", f"{TODAY:%m%d}")   # 위치 다시 (줄 수 같아야 함)
        idx = [i for i, g in enumerate(G) if g.get("da_date") == p["date"] and str(g.get("no_acct")) == p["no"]]
        if len(idx) != 2:
            raise w.Stop(f"{p['date']} {p['no']} 고친 뒤 줄 {len(idx)}개 — 멈춤")
        # insert_line 은 idx[-1]+1 자리(=차변 줄 자리, 같은 전표)에 새 줄을 넣는다
        w.insert_line(sa, G, [idx[0]], p["trade"], p["fee"], acct_in=FEE[:3], remark=G[idx[0]].get("nm_remark"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("plan")
    ap.add_argument("--firm", default="에이블투앤티포")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--max", type=int)
    a = ap.parse_args()
    plan = read_plan(a.plan)
    print(f"고칠표 {len(plan)}줄")
    from playwright.sync_api import sync_playwright
    w.FIRM = a.firm
    with sync_playwright() as pw:
        c = pw.chromium.connect_over_cdp(w.CDP).contexts[0]
        sa = w.open_slip(c)
        G = w.show_period(sa, "0101", f"{TODAY:%m%d}")
        print(f"일반전표 {len(G)}줄")
        todo = []
        for p in plan:
            pos, why = find(G, p)
            print(f"  {p['date']} 전표 {p['no']}: {'고칠 수 있음' if pos else why}"
                  f"{' (계정 바꿈)' if pos and p['acct'] != '25300' else ''}{' + 수수료 줄' if pos and p['fee'] else ''}")
            if pos:
                todo.append(p)
        todo = todo[:a.max]
        if not a.apply:
            print(f"미리보기 끝 — 고칠 {len(todo)}줄. 실제는 --apply (처음 --max 1)")
            return
        for p in todo:
            G = w.show_period(sa, "0101", f"{TODAY:%m%d}")
            pos, why = find(G, p)
            if not pos:
                raise w.Stop(f"{p['date']} {p['no']} 다시 찾기 실패 — {why}")
            fix_one(sa, G, p, pos)
            sa.wait_for_timeout(1500)
            G = w.show_period(sa, "0101", f"{TODAY:%m%d}")
            ok = check(G, p)
            print(f"  {p['date']} 전표 {p['no']}: 재조회 {'같음' if ok else '★다름'}")
            if not ok:
                raise w.Stop("재조회가 고칠표와 다름 — 사람 확인")


if __name__ == "__main__":
    try:
        main()
    except w.Stop as e:
        print(f"멈춤 — {e}"); sys.exit(1)
