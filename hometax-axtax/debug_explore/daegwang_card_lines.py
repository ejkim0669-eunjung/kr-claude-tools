"""대광건화 10월: 위하고 매입매출장 17 줄 ↔ 카드사 파일 줄 금액 맞추기 (조사용, 금액은 파일에만)."""
import sys, os, json, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_cash_match_axtax as wm
from playwright.sync_api import sync_playwright
OUT = os.path.join(os.environ["TEMP"], "claude", "s", "836965345686", "scratchpad", "wh_rows.json")
biz = [b for n, bs in wm.name_to_biz(wm.load_config()[0]["list"]).items() if "대광건화" in n for b in bs]
assert len(biz) == 1, len(biz)
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(wm.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    rows, post = wm.query_wehago(ctx, main, biz[0])
json.dump(rows, open(OUT, "w", encoding="utf-8"), ensure_ascii=False)
r17 = [r for r in rows if r.get("ty_col") is None and r.get("ty_mth2") == 17 and str(r.get("dm_gubun")) == "202610"]
print("칸 이름:", sorted(r17[0].keys()))
