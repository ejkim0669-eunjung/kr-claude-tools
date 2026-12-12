# 전표1(2026-02-06 전표 8)에 2025-11-01 '양덕원리 인건비'(실제는 녹촌리 건물 원가, 적요 오기 — 사용자 2026-12-10) 금액 더하기
# 건물 차변 += X, 건설중인자산 대변 += X. 기수를 2026 으로 되돌린 뒤 진행.
# python -I slip8_fix.py           미리보기(쓰기 없음)
# python -I slip8_fix.py --apply   ★'실제 수정' 뒤에만. 금액 칸 두 개 W.edit → 재조회 확인
import sys, os, re, datetime
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, wehago_invest_check_axtax as I
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
X = int(re.search(r"\[보류\].* (\d+)\n", open(os.path.join(HERE, "대체전표안_20260206.txt"), encoding="utf-8").read()).group(1))
apply = "--apply" in sys.argv
d = lambda v: f"{len(str(abs(v)))}자리"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    I.set_year(c, datetime.date.today().year)
    sa = W.open_slip(c); sa.bring_to_front()
    if "2026.01.01" not in I.hdr(sa):
        raise SystemExit(f"기수 머리 {I.hdr(sa)} — 2026 아님")
    rows = W.show_period(sa, "0206", "0206")
    s8 = [i for i, r in enumerate(rows) if str(r.get("no_acct")) == "8"]
    b = [i for i in s8 if str(rows[i]["cd_acctit"]) == "20200" and str(rows[i]["ty_gubn"]) == "3"]
    k = [i for i in s8 if str(rows[i]["cd_acctit"]) == "21400" and str(rows[i]["ty_gubn"]) == "4"]
    if len(s8) != 3 or len(b) != 1 or len(k) != 1:
        raise SystemExit(f"전표 8 모양이 다름 (줄 {len(s8)}, 건물 {len(b)}, 건설중 {len(k)}) — 멈춤")
    ob, ok_ = int(rows[b[0]]["mn_bungae1"]), int(rows[k[0]]["mn_bungae2"])
    print(f"더할 금액 {d(X)} | 건물 차변 {d(ob)} → {d(ob + X)} | 건설중인자산 대변 {d(ok_)} → {d(ok_ + X)}")
    if apply:
        W.edit(sa, b[0], "mn_bungae1", ob, ob + X); sa.wait_for_timeout(1500)
        W.edit(sa, k[0], "mn_bungae2", ok_, ok_ + X); sa.wait_for_timeout(1500)
        rows = W.show_period(sa, "0206", "0206")
        s8 = [r for r in rows if str(r.get("no_acct")) == "8"]
        nb = [int(r["mn_bungae1"]) for r in s8 if str(r["cd_acctit"]) == "20200"]
        nk = [int(r["mn_bungae2"]) for r in s8 if str(r["cd_acctit"]) == "21400"]
        ch = sum(int(r.get("mn_bungae1") or 0) for r in s8); da = sum(int(r.get("mn_bungae2") or 0) for r in s8)
        good = nb == [ob + X] and nk == [ok_ + X] and ch == da
        print("재조회:", "건물·건설중인자산 금액 맞음, 차대 같음" if good else "★다름 — 사람 확인")
        if not good:
            raise SystemExit(1)
    print("끝", "(실제 수정)" if apply else "(미리보기)")
