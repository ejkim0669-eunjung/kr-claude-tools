# 전표1(2026-02-06 전표 8) 안에서 건물 차변 → 토지 차변으로 금액 옮기기 (2026-12-10: 2025-10-01 토목설계용역비, 사용자 지시)
# python -I slip8_move.py [--key 적요글자] [--year 2024] [--apply]   ★--apply 는 '실제 수정' 뒤에만. 차변 두 줄 금액만 W.edit, 재조회 확인
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, wehago_invest_check_axtax as I
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
KEY = sys.argv[sys.argv.index("--key") + 1] if "--key" in sys.argv else "토목설계용역비"
YEAR = sys.argv[sys.argv.index("--year") + 1] if "--year" in sys.argv else "2025"
line = [l for l in open(os.path.join(HERE, f"원장대조_{YEAR}.txt"), encoding="utf-8") if KEY in l]
assert len(line) == 1, f"{KEY} 줄 {len(line)}개"
h = line[0].split(" | ")[0].split()
X = int(h[3][1:]) - int(h[4][1:])
apply = "--apply" in sys.argv
d = lambda v: f"{len(str(abs(v)))}자리"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    if "2026.01.01" not in I.hdr(sa):
        raise SystemExit("기수가 2026 아님")
    rows = W.show_period(sa, "0206", "0206")
    s8 = [i for i, r in enumerate(rows) if str(r.get("no_acct")) == "8"]
    t = [i for i in s8 if str(rows[i]["cd_acctit"]) == "20100"]; b = [i for i in s8 if str(rows[i]["cd_acctit"]) == "20200"]
    if len(s8) != 3 or len(t) != 1 or len(b) != 1:
        raise SystemExit("전표 8 모양이 다름 — 멈춤")
    ot, ob = int(rows[t[0]]["mn_bungae1"]), int(rows[b[0]]["mn_bungae1"])
    print(f"옮길 금액 {d(X)} ({h[0]} {h[1]}) | 토지 {d(ot)} → {d(ot + X)} | 건물 {d(ob)} → {d(ob - X)}")
    if apply:
        W.edit(sa, t[0], "mn_bungae1", ot, ot + X); sa.wait_for_timeout(1500)
        W.edit(sa, b[0], "mn_bungae1", ob, ob - X); sa.wait_for_timeout(1500)
        rows = W.show_period(sa, "0206", "0206")
        s8 = [r for r in rows if str(r.get("no_acct")) == "8"]
        nt = [int(r["mn_bungae1"]) for r in s8 if str(r["cd_acctit"]) == "20100"]; nb = [int(r["mn_bungae1"]) for r in s8 if str(r["cd_acctit"]) == "20200"]
        ch = sum(int(r.get("mn_bungae1") or 0) for r in s8); da = sum(int(r.get("mn_bungae2") or 0) for r in s8)
        good = nt == [ot + X] and nb == [ob - X] and ch == da
        print("재조회:", "토지·건물 금액 맞음, 차대 같음" if good else "★다름 — 사람 확인")
        if not good: raise SystemExit(1)
    print("끝", "(실제 수정)" if apply else "(미리보기)")
