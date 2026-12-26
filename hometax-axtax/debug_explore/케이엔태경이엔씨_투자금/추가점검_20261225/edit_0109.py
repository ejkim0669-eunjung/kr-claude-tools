# 케이엔태경 2026-01-09 전표3(남양주시 출금) 차변 미지급금 → 건물 (★쓰기, --apply 때만) — 2026-12-25 (지방세\fix_1023_1130.py 방식)
# 근거: 거래처 확인 '케이엔태경 출금확인 .xlsx' = 상하수도 원인자 부담금 / 예규 법인46012-1453·서면2팀-2145 건물 취득가액
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
DAY, NO, OUT, REM = "0109", "3", 100526260, "녹촌리 신축 상하수도 원인자부담금(남양주시)"
num = lambda r: int(float(r.get("mn_bungae1") or 0)) or int(float(r.get("mn_bungae2") or 0))
key = lambda rows, mine: sorted((str(r["no_acct"]), str(r["cd_acctit"]), str(r["ty_gubn"]), num(r)) for r in rows if r.get("da_date") and (str(r["no_acct"]) == NO) == mine)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, DAY, DAY)
    i = [k for k, r in enumerate(rows) if str(r.get("no_acct")) == NO and str(r.get("cd_acctit")) == "25300"]
    if key(rows, True) != sorted([(NO, "25300", "3", OUT), (NO, "10300", "4", OUT)]) or len(i) != 1 or "남양주" not in str(rows[i[0]].get("nm_remark")):
        raise W.Stop("1/9 전표3 이 예상과 다름 — 멈춤")
    print("1/9 전표3 예상과 같음: 차변 미지급금 → 20200 건물", len(str(OUT)), "자리")
    if "--apply" not in sys.argv:
        print("미리보기 — 쓰기 없음"); sys.exit()
    others = key(rows, False)
    W.edit(sa, i[0], "cd_acctit", "25300", "202")
    if str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i[0]})").get("cd_acctit")) != "20200":
        raise W.Stop("계정이 안 바뀜 — 멈춤")
    W.edit(sa, i[0], "nm_remark", str(rows[i[0]].get("nm_remark") or ""), REM)
    rows = W.show_period(sa, DAY, DAY)
    ok = key(rows, True) == sorted([(NO, "20200", "3", OUT), (NO, "10300", "4", OUT)]) and key(rows, False) == others
    print("재조회", "같음, 다른 전표 그대로" if ok else "★다름 — 사람 확인")
