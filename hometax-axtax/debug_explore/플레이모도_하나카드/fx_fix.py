# 플레이모도클럽 하나카드 명세서6 해외 7건 → 청구 원금으로, 11/25 보충 전표(4번)는 해외수수료 합계만 — 2026-12-16 사용자 요청
# python -I fx_fix.py           미리보기(쓰기 없음)
# python -I fx_fix.py --apply   전표마다 차변·대변(미지급금 하나카드) 금액 두 칸 W.edit → 재조회 확인
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "플레이모도클럽"
apply = "--apply" in sys.argv
d = lambda v: f"{len(str(abs(v)))}자리"
# (MMDD, 전표번호, 적요에 든 글자, 청구 원금) — 명세서6 해외이용내역 상세
FX = [("1016", "1", "BG3KE92X44", 4418), ("1025", "3", "3Y26F8WW44", 22930), ("1026", "5", "ALHXJ8WW44", 22959),
      ("1027", "5", "79EZ9AJX44", 36795), ("1028", "2", "EJN8L9EX44", 36795), ("1028", "3", "LAPASSION", 63181),
      ("1029", "4", "BX73HA6X44", 62734)]
FEE = 491   # 명세서6 해외수수료 합계 — 보충 전표에 남길 금액
JOBS = FX + [("1125", "4", "명세서6", FEE)]


def slip(sa, mmdd, no, key):
    rows = W.show_period(sa, mmdd, mmdd)
    s = [i for i, r in enumerate(rows) if str(r.get("no_acct")).lstrip("0") == no]
    dr = [i for i in s if str(rows[i]["ty_gubn"]) == "3"]
    cr = [i for i in s if str(rows[i]["ty_gubn"]) == "4" and rows[i]["cd_acctit"] == "25300" and "하나카드" in str(rows[i].get("nm_trade"))]
    if len(s) != 2 or len(dr) != 1 or len(cr) != 1 or key not in str(rows[cr[0]].get("nm_remark")).replace(" ", ""):
        raise SystemExit(f"{mmdd} 전표 {no} 모양이 다름 (줄 {len(s)}, 차변 {len(dr)}, 미지급금 {len(cr)}) — 멈춤")
    a, b = int(rows[dr[0]]["mn_bungae1"]), int(rows[cr[0]]["mn_bungae2"])
    if a != b:
        raise SystemExit(f"{mmdd} 전표 {no} 차대 다름 — 멈춤")
    return rows, dr[0], cr[0], a, rows[dr[0]]["nm_acctit"]


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    plan = []
    for mmdd, no, key, new in JOBS:
        rows, i, j, old, acct = slip(sa, mmdd, no, key)
        plan.append((mmdd, no, key, new, old))
        print(f"{mmdd} 전표{no} 차변 {acct} / 대변 미지급금 | {d(old)} → {d(new)} ({'늘림' if new > old else '줄임' if new < old else '같음'})")
        sa.wait_for_timeout(1500)
    tot = sum(n - o for _, _, _, n, o in plan)
    print("전체 미지급금 증감", tot, "(0이어야 결제액과 그대로 맞음)")
    if tot != 0:
        raise SystemExit("증감 합이 0 아님 — 멈춤")
    if apply:
        for mmdd, no, key, new, old in plan:
            if new == old:
                continue
            rows, i, j, cur, _ = slip(sa, mmdd, no, key)
            W.edit(sa, i, "mn_bungae1", cur, new); sa.wait_for_timeout(1500)
            W.edit(sa, j, "mn_bungae2", cur, new); sa.wait_for_timeout(1500)
            rows, i, j, got, _ = slip(sa, mmdd, no, key)   # 재조회 — 차대 같은지까지 slip() 이 봄
            if got != new:
                raise SystemExit(f"{mmdd} 전표{no} 재조회 금액이 다름 — 사람 확인")
            print(f"  {mmdd} 전표{no} 고침·재조회 맞음")
            sa.wait_for_timeout(2000)
    print("끝", "(실제 수정)" if apply else "(미리보기)")
