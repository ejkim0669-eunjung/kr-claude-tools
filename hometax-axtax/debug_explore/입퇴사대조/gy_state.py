"""고용산재 토탈 탭 상태만 읽기 (주소·로그인/로그아웃 글자 유무, 입력값은 읽지 않음)"""
import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=30000)
    for pg in b.contexts[0].pages:
        if "comwel" in pg.url:
            print(pg.url.split("?")[0], [ (w, pg.get_by_text(w,exact=True).count()) for w in ("로그인","로그아웃","보험료정보 조회","민원접수/신고")], "길이", len(pg.inner_text("body")))
