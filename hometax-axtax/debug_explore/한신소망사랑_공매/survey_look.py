# 한신소망사랑 매입매출전표 1~12월에서 KEY(인자) 거래처 줄 찾기 → 아래 분개 계정 읽기(읽기만) — 2026-12-10 (케이엔태경 sabk_look.py 복사)
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__))
KEY = sys.argv[1] if len(sys.argv) > 1 else "우신"
got = []
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    sa.on("response", lambda r: got.append(r) if "sabk0103" in r.url and r.request.method == "GET" else None)
    out = []
    for m in range(1, 13):
        rows, _ = L.query(sa, m); sa.wait_for_timeout(2000)
        for i, r in enumerate(rows):
            if KEY in str(r.get("nm_trade") or ""):
                got.clear()
                sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(3000)
                bun = None
                for g in got:
                    try:
                        b = g.json()
                        if "cd_acctit" in json.dumps(b, ensure_ascii=False): bun = b
                    except Exception: pass
                sa.screenshot(path=os.path.join(HERE, f"{KEY}_{m}월_{i}.png"))
                out.append({"month": m, "row": r, "bungae": bun})
json.dump(out, open(os.path.join(HERE, f"{KEY}_매입매출.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
for o in out:
    r = o["row"]
    print(r.get("da_date"), r.get("no_acct"), "유형", r.get("ty_mth") or r.get("nm_mth") or r.get("cd_mth"), "품명", r.get("nm_good"), "| 분개 있음" if o["bungae"] else "| 분개 못 받음")
print("찾은 줄", len(out))
