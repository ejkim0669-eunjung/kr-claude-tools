import sys, re; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "/account" in x.url and "한미에프앤에프" in x.locator("body").inner_text()[:3000]]
    print(len(sa), [x.url[-40:] for x in sa])
    x = sa[0]
    print(x.evaluate("()=>{const a=document.querySelector('a#SAAS0107');if(!a)return null;let e=a,p=[];while(e){if(e.id)p.push(e.id);e=e.parentElement}return [a.innerText,p.join('<')]}"))
    print(x.evaluate("()=>[...document.querySelectorAll('a[id^=menu_]')].map(a=>a.id+':'+a.innerText.trim()).join(' | ')"))
