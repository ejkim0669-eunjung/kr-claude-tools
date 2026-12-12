# -*- coding: utf-8 -*-
"""조사용(읽기만): 분개장(SABK0113) 화면에서 '조회'만 눌러 응답 json 저장, 연구 관련 줄 요약(금액은 자릿수만)."""
import sys, os, json, collections
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "smarta" in x.url and "SABK0113" in x.url]
    assert len(sa) == 1, len(sa)
    sa = sa[0]
    got = []
    sa.on("response", lambda r: got.append(r) if "api.wehago.com/smarta/" in r.url and "common" not in r.url else None)
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    sa.wait_for_timeout(10000)
    out = []
    for r in got:
        try:
            out.append({"url": r.url, "json": r.json()})
        except Exception:
            out.append({"url": r.url})
        print(r.url[:160])
    json.dump(out, open(os.path.join(HERE, "sabk0113.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
