"""SmartA 회계 첫 화면(전체메뉴)으로 돌아가 메뉴 링크의 속성 보기 (읽기만)."""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    sa.evaluate("()=>{location.hash=location.hash.replace(/account\\/SAAC\\d{4}\\?sao&[^]*$/,'account?wehagoT')}"); sa.wait_for_timeout(6000)
    print(sa.url.split("?")[0])
    for n in ["자료수집현황", "전표전송현황", "현금영수증", "신용카드"]:
        el = sa.get_by_text(n, exact=True)
        for i in range(el.count()):
            print(n, el.nth(i).evaluate("e=>{let x=e;const o=[];for(let k=0;k<3&&x;k++,x=x.parentElement)o.push(x.tagName+'#'+x.id+'.'+x.className+' '+[...x.attributes].map(a=>a.name+'='+a.value).join(','));return o.join(' < ')}")[:400])
