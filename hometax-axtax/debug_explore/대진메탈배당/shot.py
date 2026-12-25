import sys,os
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]
    t=[x for x in c.pages if 'SWTA0112' in x.url and '대진메탈' in x.title()]; print(len(t)); sa=t[-1]
    print(dlg(sa),[b.inner_text() for b in sa.locator('button:visible').all() if b.inner_text().strip()]); sa.screenshot(path=os.path.join(D,'shot.png'))
