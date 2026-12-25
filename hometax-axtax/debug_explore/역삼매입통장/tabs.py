import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
with sync_playwright() as p:
    for x in p.chromium.connect_over_cdp(au.CDP).contexts[0].pages:
        if "wehago" in x.url: print(x.title(), "|", x.url[28:75], "로그인화면" if au.is_login(x) else "")
