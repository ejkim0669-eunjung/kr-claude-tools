# 카드·현금 화면 기간 칸 모양 조사(읽기만). 숫자 외 글씨 그대로, 상호 출력 없음
import sys, os, re, openpyxl
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as A, wehago_unsent_period_axtax as U
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
ws = openpyxl.load_workbook(A.LIST, data_only=True, read_only=True).worksheets[0]
r = list(ws.iter_rows(min_row=2, values_only=True))[row - 1]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = A.open_smarta(ctx, main, re.sub(r"\D", "", str(r[3])), str(r[2]).strip(), row)
    try:
        A.survey(sa)
        sc = U.open_card(ctx, sa, item, side)
        try:
            sc.set_default_timeout(8000)
            try:
                A.cc_prepare(sc, side, "0101")
            except Exception as e:
                print("멈춤:", str(e).splitlines()[0][:150])
                sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\985703481989\scratchpad\z9.png")
                print(sc.evaluate(r"""()=>[...document.querySelectorAll('.WSC_LUXDialog')].filter(d=>d.offsetParent)
                  .map(d=>d.innerText.replace(/\d/g,'9').replace(/\s+/g,' ').slice(0,200))"""))
                raise SystemExit
            print(sc.evaluate(r"""()=>[...document.querySelectorAll('[class*=period], [class*=date]')].filter(e=>e.offsetParent)
              .slice(0,15).map(e=>e.tagName+'.'+e.className.slice(0,60)+' | '+(e.innerText||e.value||'').replace(/\s+/g,' ').slice(0,60))"""))
        finally:
            sc.close()
    finally:
        sa.close()
