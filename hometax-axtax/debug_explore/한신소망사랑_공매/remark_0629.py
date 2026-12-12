# ★쓰기: 2026-06-29 일반전표 3번(토지/건설중인자산 대체) 두 줄 적요 → '수임료 토지 대체' — 2026-12-10
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
NEW = "수임료 토지 대체"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0629", "0629")
    idx = [i for i, r in enumerate(rows) if str(r.get("no_acct")) == "3" and r.get("cd_acctit")]
    if sorted(str(rows[i]["cd_acctit"]) for i in idx) != ["20100", "21400"]:
        raise W.Stop(f"3번 전표 줄이 예상(토지·건설중인자산)과 다름 {[rows[i]['cd_acctit'] for i in idx]}")
    for i in idx:
        old = rows[i].get("nm_remark") or ""
        if old != NEW:
            W.edit(sa, i, "nm_remark", old.replace(",", ""), NEW)   # edit 는 편집칸 값의 쉼표를 빼고 비교
    rows = W.show_period(sa, "0629", "0629")
    got = [(str(r["cd_acctit"]), r.get("nm_remark")) for r in rows if str(r.get("no_acct")) == "3" and r.get("cd_acctit")]
    print("재조회", got, "같음" if all(t == NEW for _, t in got) and len(got) == 2 else "★다름")
