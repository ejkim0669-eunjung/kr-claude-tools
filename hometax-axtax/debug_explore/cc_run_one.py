# send_cardcash 하나를 오류 위치(traceback)까지 보며 실행. 인자: 명단번호 항목 매입|매출 dry|apply
import sys, traceback; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side, mode = int(sys.argv[1]), sys.argv[2], sys.argv[3], sys.argv[4]
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        import os
        if os.environ.get("ROWDUMP"):
            orig=w.plan_cardcash
            def pc(rows,*a):
                todo,ed=orig(rows,*a)
                for r in todo: print("대상줄 st",r["st"],"유형",r["mth"],"차변",r["chacd"],r["cha"],"구분",r["biz"],"국세청",r["gj"])
                return todo,ed
            w.plan_cardcash=pc
        print(w.send_cardcash(ctx, sa, row, t[2], item, side, w.OPEN_DAY.get(row) or f"{w.START_MONTH[t[1]]:02d}01", mode == "apply"))
    except Exception:
        print("".join(l for l in traceback.format_exc().splitlines(True) if "wehago_autoslip" in l or "cc_run" in l or "Error" in l or "intercepts" in l)[:2500])
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
