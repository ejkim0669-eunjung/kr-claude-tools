# -*- coding: utf-8 -*-
"""조사용(읽기만): 급여자료입력 11월 조회 응답(json) 모양 — 사람별 지급액계·연구개발비가 있는지. 엑셀 값과 대조."""
import sys, os, json, time, tempfile
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
from dohwa_payroll_check_axtax import nav, download_run, read_down
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "humanresource" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]][0]
    nav(sa, "SWSA0101")
    with tempfile.TemporaryDirectory() as tmp:
        t = time.time(); f, j = download_run(sa, 2026, 11, 25, "2", tmp); print("조회+내려받기", round(time.time() - t), "초")
        x = read_down(f)
    json.dump(j, open(os.path.join(HERE, "swsa0101_pay_11.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    def walk(o, path=""):
        if isinstance(o, dict):
            for k, v in o.items():
                walk(v, path + "." + k)
        elif isinstance(o, list) and o and isinstance(o[0], dict):
            print(path, len(o), "줄, 칸:", sorted(o[0])[:60])
    walk(j)
    print("엑셀 김동민 지급액계", len(str(x["김동민"]["지급액계"])), "자리")
