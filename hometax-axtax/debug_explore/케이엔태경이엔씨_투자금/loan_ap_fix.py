# 케이엔태경이엔씨 농협(대출) 2026 통장 출금 23줄 차변 미지급금(25300) → 이자비용(93100) (2026-12-11, 일회용, interest_fix.py 복사)
# python -I loan_ap_fix.py            미리보기(쓰기 없음: 줄 찾기 + 새 줄에서 이자비용 계정 이름 확인 후 취소)
# python -I loan_ap_fix.py --apply    ★'실제 수정' 뒤에만. 줄마다 계정 칸만 고침(W.edit), 끝나면 재조회
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
import wehago_journal_entry_axtax as J
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
DAYS = {"0526": 3, "0625": 3, "0727": 3, "0825": 3, "0928": 3, "1026": 3, "1125": 3}   # 원장_253_2026.json 농협(대출) 098001 줄 수, 합 23
NEW, NEW3, NEW_NM = "93100", "931", "이자비용"
OLD, TRADE = "25300", "098001"
apply = "--apply" in sys.argv
d = lambda v: f"{len(str(v))}자리"


def targets(rows, md):
    return [i for i, r in enumerate(rows) if str(r.get("da_date", ""))[4:] == md and str(r.get("cd_acctit")) == OLD
            and str(r.get("nm_remark") or "").startswith("대출") and str(r.get("cd_trade") or "").lstrip("0") == TRADE.lstrip("0")]


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    if not apply:   # 이자비용 계정이 화면에서 그 이름으로 나오는지 (새 줄, 금액 전 취소)
        W.show_period(sa, "0225", "0225")
        nm = J.put_line(sa, {"side": "차변", "code": NEW, "name": NEW_NM, "amt": 1, "remark": ""}, "02", "25", probe=True)
        sa.evaluate("() => Grids.getActiveGrid().cancel()")
        print("이자비용 계정 확인:", NEW, nm)
    for md, n in DAYS.items():
        rows = W.show_period(sa, md, md)
        idx = targets(rows, md)
        pre = sum(1 for r in rows if str(r.get("da_date", ""))[4:] == md and str(r.get("cd_acctit")) == NEW and str(r.get("nm_remark") or "").startswith("대출"))
        print(f"== {md}: 대상 {len(idx)}줄 (기대 {n})")
        if len(idx) != n:
            raise SystemExit("줄 수가 다름 — 멈춤")
        for i in idx:
            r = rows[i]
            print(f"  전표 {r['no_acct']} {r['ty_gubn']} {r["cd_acctit"]}→{NEW} {d(int(r.get('mn_bungae1') or 0))} | {r.get('nm_remark')}")
            if apply:
                W.edit(sa, i, "cd_acctit", OLD, NEW3); sa.wait_for_timeout(1500)
        if apply:
            rows = W.show_period(sa, md, md)
            left = targets(rows, md)
            new = [r for r in rows if str(r.get("da_date", ""))[4:] == md and str(r.get("cd_acctit")) == NEW and str(r.get("nm_remark") or "").startswith("대출") and str(r.get("cd_trade") or "").lstrip("0") == TRADE.lstrip("0")]
            print(f"  재조회: {OLD} 남은 {len(left)}줄, {NEW} {len(new)}줄")
            if left or len(new) != n + pre:
                raise SystemExit("재조회 결과 다름 — 멈춤")
        sa.wait_for_timeout(2000)
    print("끝", "(실제 수정)" if apply else "(미리보기)")
