"""읽기만: 대상 회사마다 12월·11월 지급일 목록(pay_right) → survey.json. 출력은 명단번호·지급일·구분·인원만."""
import sys, os, json, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_notice_axtax as wn
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP
EX = ("한국대학봉사회", "큐플러스", "플레이모도")
OUT = r"C:\hometax-axtax\debug_explore\급여대장12월\survey.json"
res = json.load(open(OUT, encoding="utf-8")) if os.path.exists(OUT) else {}
K = ("dt_pay", "fg_pay", "num", "yn_close")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for idx, name, biz in wn.load_targets(set()):
        if any(e in name for e in EX) or str(idx) in res:
            continue
        r = {}
        for m in (12, 11):
            for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
            try:
                sa, why = open_screen(c, main, biz, "")
            except Exception as e:
                sa, why = None, str(e).splitlines()[0][:80]
            if not sa:
                r[m] = why; break
            try:
                d, rows = paydays(sa, 2026, m)
                r[m] = [{k: x.get(k) for k in K} for x in rows] if d else rows
            except Exception as e:
                r[m] = "오류 " + str(e).splitlines()[0][:80]
            finally:
                sa.close()
            if m == 12 and isinstance(r[12], list) and r[12]:
                break   # 12월 이미 있음 → 11월 안 봄
            time.sleep(3)
        res[str(idx)] = r
        json.dump(res, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print(idx, json.dumps(r, ensure_ascii=False), flush=True)
        time.sleep(3)
