"""조회만: 피티솔루션 전자세금계산서 매출 7·8·9월 월별 → 월별_매출.json"""
import sys, os, json, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import settlement_check_axtax as S, hometax_axtax as ha
from playwright.sync_api import sync_playwright
biz = S.find_biz("피티솔루션"); out = {}
ha.navigate_to_screen(S.InvScreen(), time.time() + 90, notify_every=60)
with sync_playwright() as p:
    b = ha.connect_chrome(p); _, pg = ha.find_hometax_page(b); ha.switch_client(pg.main_frame, biz); dl = []
    pg.on("dialog", lambda d: (dl.append(d.message), d.accept()))
    for m in (7, 8, 9):
        out[m] = S.ht_query(pg, "전자세금계산서", "매출", (f"{m}월", m, m, None), 2026, dl, biz[-4:]); print(m, {k: (v if k == "매수" else len(str(v))) for k, v in out[m].items()}); time.sleep(3)
    pg.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "합계표_매출9월.png"))
json.dump(out, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "월별_매출.json"), "w", encoding="utf-8"), ensure_ascii=False)
