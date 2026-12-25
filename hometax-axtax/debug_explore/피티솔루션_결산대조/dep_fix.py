# -*- coding: utf-8 -*-
"""★쓰기(--apply): 피티솔루션 12/31 상각 전표 1~7번 금액을 고정자산관리대장(상각_수정전.json fa) 금액으로. 대변 = 그 전표 차변 합. 다른 줄·칸은 그대로인지 재조회 대조. 여러 번 돌려도 이미 맞는 줄은 건너뜀"""
import sys, json, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_autoslip_send_axtax as A, wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "피티솔루션"; n = lambda v: int(float(v or 0)); s = lambda v: str(v or "").strip()
d = json.load(open("상각_수정전.json", encoding="utf-8")); K = collections.Counter()
for r in d["fa"]:
    if r.get("cd_acctit"): K[s(r["nm_fixast"]) if s(r["nm_acctit"]) == "차량운반구" else s(r["nm_acctit"])] += n(r["mn_codepre"])
idk = lambda g: (g["da_date"], s(g["no_acct"]), s(g["ty_gubn"]), s(g["cd_acctit"]), s(g.get("cd_trade")), s(g["nm_trade"]), s(g["nm_remark"]))
val = lambda g: (n(g["mn_bungae1"]), n(g["mn_bungae2"]))
G0 = [g for g in d["gl"] if s(g["da_date"])[:6] == "202612"]; want = {}
D = lambda g: g["da_date"] == 20261231 and s(g["no_acct"]) in "1234567"
slip = collections.Counter()
for g in G0:
    if D(g) and s(g["ty_gubn"]) == "3": want[idk(g)] = (K[s(g["nm_trade"])], 0); slip[s(g["no_acct"])] += K[s(g["nm_trade"])]
for g in G0:
    if D(g) and s(g["ty_gubn"]) == "4": want[idk(g)] = (0, slip[s(g["no_acct"])])
assert len(want) == 18 and all(max(v) > 0 for v in want.values()) and sum(v[0] for v in want.values()) == sum(v for v in K.values())
print("바꿀 줄", sum(val(g) != want[idk(g)] for g in G0 if D(g)), "비용 합 = 대장 합")
if "--apply" not in sys.argv: sys.exit()
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]; assert len(main) == 1
    sa = A.open_smarta(c, main[0], W.biz_no(), "피티솔루션")
    try:
        assert "피티솔루션" in sa.locator("body").inner_text()[:3000]
        sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1000); sa.locator("a#SABK0102").filter(visible=True).first.click(); sa.wait_for_timeout(6000); assert "SABK0102" in sa.url
        read = lambda: W.show_period(sa, "1201", "1231")
        rows = read(); base = [(idk(g), val(g)) for g in rows if g["da_date"] and not D(g)]; assert collections.Counter(base) == collections.Counter((idk(g), val(g)) for g in G0 if not D(g)), "12월 다른 전표가 백업과 다름"
        for i, g in enumerate(rows):
            if not D(g): continue
            w = want[idk(g)]; v = val(g)
            if v == w: continue
            col = 0 if w[0] else 1; W.edit(sa, i, ("mn_bungae1", "mn_bungae2")[col], v[col], w[col])
            now = sa.evaluate("(i)=>Grids.getActiveGrid().getDataProvider().getJsonRow(i)", i); assert idk(now) == idk(g) and val(now) == w, f"{i} 줄 다름"
            print("고침", g["no_acct"], g["nm_acctit"], s(g["nm_trade"]), flush=True)
        r2 = read(); assert collections.Counter((idk(g), val(g)) for g in r2 if g["da_date"] and not D(g)) == collections.Counter(base), "★다른 전표가 바뀜"
        got = {idk(g): val(g) for g in r2 if D(g)}; bal = sum(v[0] - v[1] for v in got.values()); print("[재조회] 줄", len(rows), len(r2), "상각 18줄 대장과", "같음" if got == want else "다름", "차대", bal, "비용합=대장합", sum(v[0] for v in got.values()) == sum(K.values()))
    except (Exception, SystemExit) as e: sa.screenshot(path="상각_멈춤.png"); raise
    finally: sa.close()
