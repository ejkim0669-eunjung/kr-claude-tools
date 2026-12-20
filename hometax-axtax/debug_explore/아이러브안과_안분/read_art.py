# -*- coding: utf-8 -*-
"""읽기만: 아이러브아트센터 매입매출전표(SABK0103) 2026 1~12월 → art_sb_2026.json (전기·수도 고지 금액 찾기)"""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import ilove_slip_axtax as S
from playwright.sync_api import sync_playwright
S.FIRM = sys.argv[1] if len(sys.argv) > 1 else "아이러브아트센터"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(S.CDP if hasattr(S, "CDP") else "http://127.0.0.1:9333").contexts[0]
    sa, new = S.open_screen(c)
    print("탭:", sa.title())
    sa.locator("button:visible", has_text="기간").first.click(); sa.wait_for_timeout(1500)   # 첫 화면이 월별이면 기간 칸이 없음
    out = []
    for m in range(1, 13):
        rows, _ = S.query(sa, m); out += rows; print(m, "월", len(rows), "줄")
        sa.wait_for_timeout(2000)
    sa.close()   # SmartA 탭 쌓임 방지
    json.dump(out, open(os.path.join(HERE, "art_sb_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
