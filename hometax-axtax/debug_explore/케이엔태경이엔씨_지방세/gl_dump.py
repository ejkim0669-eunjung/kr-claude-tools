# 케이엔태경이엔씨 2026 일반전표 1~12월 읽기(읽기만) — 2026-12-10
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
HERE = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0101", "1231")
json.dump(rows, open(os.path.join(HERE, "일반전표_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
print("줄", len(rows)); print("칸", list(rows[0].keys()) if rows else "-")
