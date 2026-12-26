# 다른 칸 재확인(조회만): 그외를 다시 읽으며 달별 줄 수·금액 필드 합(사람 자료 없음)을 남기고, 근로 인원은 급여자료입력 지급일 창 인원과 견줌
import sys, os, json, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_paystmt_year_check_axtax as W, wehago_paystmt_sheet_axtax as S
from playwright.sync_api import sync_playwright
import openpyxl, re
log = []; real = S.by_month
def by_month(rows, dk, pk, amt, inc, inh):
    t = {}
    for x in rows:
        d = str(x.get(dk) or "").replace("-", "")[:6]; a = t.setdefault(d, {"줄수": 0, "사람": set(), "합": {}}); a["줄수"] += 1; a["사람"].add(x.get(pk))
        for k, v in x.items():
            if re.match(r"(am|tax|mn)_", k) and isinstance(v, (int, float)) and v: a["합"][k] = a["합"].get(k, 0) + v
    log.append((dk, amt, {k: dict(줄수=v["줄수"], 사람=len(v["사람"]), 합=v["합"]) for k, v in t.items()}))
    return real(rows, dk, pk, amt, inc, inh)
S.by_month = by_month
for k in (4, 6, 27, 31, 32, 37, 38, 40, 42):
    log.clear(); sys.argv = ["x", "--sheets", str(k), "--part", "그외", "--redo"]; W.main()
    json.dump(log, open(os.path.join(os.path.dirname(W.OUT), f"재확인_{k:02d}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
wb = openpyxl.load_workbook(W.XLSX, data_only=True)
roster = [(S.norm(r[2]), re.sub(r"\D", "", str(r[3] or ""))) for r in openpyxl.load_workbook(S.LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(S.CDP).contexts[0]; mp = next(x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main"))
    for k, m in ((14, 9), (17, 10), (22, 6), (42, 9), (38, 9), (38, 10), (38, 11), (9, 3), (26, 2), (26, 7), (31, 11), (33, 12), (41, 12), (35, 6)):
        ws = wb.worksheets[k - 1]; mp.bring_to_front(); sa = None
        try:
            sa, why = S.open_screen(c, mp, S.biz_of(ws, roster)[0], S.norm(ws.cell(3, 3).value))
            d, days = S.paydays(sa, W.Y, m) if sa else (None, why)
            print("인원", k, f"{m}월", [(x["dt_pay"], x["num"]) for x in days] if d else days, flush=True)
        except Exception as e: print("인원", k, m, "실패", str(e).splitlines()[0][:100], flush=True)
        if sa and not sa.is_closed(): sa.close()
        time.sleep(2)
