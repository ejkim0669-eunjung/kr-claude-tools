# PDF 를 9333 크롬 새 탭에서 열어 사진으로 (읽기용). 사용: python -I pdf_shot.py 파일.pdf 사진.png
import sys, pathlib
from playwright.sync_api import sync_playwright
src, out = sys.argv[1], sys.argv[2]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    pg = c.new_page()
    try:
        pg.set_viewport_size({"width": 1100, "height": 1500})
        pg.goto(pathlib.Path(src).resolve().as_uri()); pg.wait_for_timeout(4000)
        pg.screenshot(path=out)
    finally:
        pg.close()
