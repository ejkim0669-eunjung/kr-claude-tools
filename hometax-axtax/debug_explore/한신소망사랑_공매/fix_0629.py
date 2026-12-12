# 한신소망사랑 2026-06-29 일반전표1 미지급금(법무법인 통일) 차변 → 토지, 적요 '철거 소송비용' (★쓰기, --apply 때만) — 2026-12-10
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
APPLY = "--apply" in sys.argv


def target(rows):
    t = [i for i, r in enumerate(rows) if str(r.get("no_acct")) == "1" and str(r.get("cd_acctit")) == "25300" and str(r.get("ty_gubn")) == "3" and "통일" in str(r.get("nm_trade"))]
    if len(t) != 1:
        raise W.Stop(f"고칠 줄 {len(t)}개 — 멈춤")
    return t[0]


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0629", "0629")
    i = target(rows); amt = rows[i]["mn_bungae1"]; rem = rows[i].get("nm_remark") or ""
    print("고칠 줄", i, "미지급금 →토지, 금액", len(str(int(amt))), "자리")
    if not APPLY:
        sys.exit(0)
    W.edit(sa, i, "cd_acctit", "25300", "201")
    r = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(r.get("cd_acctit")) != "20100":
        raise W.Stop(f"계정이 {r.get('cd_acctit')} — 멈춤")
    W.edit(sa, i, "nm_remark", rem, "철거 소송비용")
    rows = W.show_period(sa, "0629", "0629")
    ok = [r for r in rows if str(r.get("no_acct")) == "1" and str(r.get("cd_acctit")) == "20100" and r.get("nm_remark") == "철거 소송비용" and r["mn_bungae1"] == amt]
    left = [r for r in rows if str(r.get("no_acct")) == "1" and str(r.get("cd_acctit")) == "25300"]
    print("재조회", "같음" if len(ok) == 1 and not left else f"★다름 ok={len(ok)} 미지급금남음={len(left)}")
