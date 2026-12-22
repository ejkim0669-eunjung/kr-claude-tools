"""--dry 로 수집 창까지만. 막히면 마지막 SmartA 화면 캡처, 스택 마지막 줄."""
import sys, traceback
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright, Page
import wehago_notice_axtax as wn
idx = int(sys.argv[1])
t = [x for x in wn.load_targets({idx})][0]
orig = Page.close
Page.close = lambda self, **k: None
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(wn.CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    try:
        print(wn.run_one(c, main, *t, 2026, 12, True))
    except Exception as e:
        tb = traceback.extract_tb(e.__traceback__)
        print("멈춘 줄:", [f"{f.lineno}:{f.line}" for f in tb if "wehago_notice" in f.filename], str(e).splitlines()[0][:100])
    sa = [x for x in c.pages if "smarta" in x.url]
    for s in sa:
        s.screenshot(path=rf"C:\hometax-axtax\debug_explore\급여대장12월\notice_{idx}.png")
        orig(s)
