# -*- coding: utf-8 -*-
"""조사·입력 보조: 열려 있는 우드브릿지 SmartA 탭(cNum=4380523)에 붙어 코드 파일 실행 후 캡처. 비밀번호 칸은 다루지 않음."""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP, is_login
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    tabs = [pg for pg in c.pages if "smarta.wehago.com" in pg.url and "4380523" in pg.url]
    if len(tabs) != 1: sys.exit(f"우드브릿지 탭 {len(tabs)}개")
    sa = tabs[0]
    if is_login(sa): sys.exit("로그인 화면")
    exec(open(os.path.join(HERE, sys.argv[1]), encoding="utf-8").read())
    sa.wait_for_timeout(800)
    sa.screenshot(path=os.path.join(HERE, "now.png"))
