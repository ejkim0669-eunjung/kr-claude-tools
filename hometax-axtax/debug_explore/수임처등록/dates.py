"""개업년월일·기수 회계기간·기수 칸 찾기(값 읽기: 날짜만) — 아직 넣지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    for lab in ("개업년월일", "기수 회계기간", "인사연도", "수임일자"):
        row = m.locator(f"tr:has(th:has-text('{lab}'))")
        ins = row.locator("input >> visible=true")
        print(lab, "줄", row.count(), "칸", ins.count(), [ins.nth(i).input_value() for i in range(ins.count())])
