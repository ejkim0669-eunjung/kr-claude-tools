# 읽기만: 세무법인 역삼 카드 3개 각각 머리말(기수)
import sys; sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=90000).contexts[0]; m=cm.wehago_main(ctx); t=X.targets({4})[0]
    for k in range(3):
        inf={}; c=X.B.open_sa(ctx,m,t[2],t[1],pick=k,info=inf)
        with X.lock(): sa=c.__enter__()
        try: X.shut(sa); print(k,inf,repr(sa.locator('body').inner_text()[:160]))
        finally: c.__exit__(None,None,None)
