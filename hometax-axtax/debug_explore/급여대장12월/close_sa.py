import sys
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    for x in c.pages:
        if "smarta" in x.url: x.close()
