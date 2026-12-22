"""태그등록 [등록] → 태그 검색 '김은정법인' 건수 50→51 확인."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    b = m.locator("button:has-text('등록') >> visible=true").filter(has_not_text='정보'); print('등록 후보', b.all_inner_texts()); b = b.filter(has_text='등록'); assert b.count() == 1, b.count()
    b.first.click(); time.sleep(2)
    print("태그창 남음:", m.locator("text=태그등록 >> visible=true").count())
    box = m.get_by_placeholder(SEARCH_PH).first
    box.fill("김은정법인"); box.press("Enter"); time.sleep(3)
    print("김은정법인 →", m.locator("text=/담당 수임처/ >> visible=true").first.inner_text().replace("\n", " ")[:20],
          "| 선앤선 보임:", m.locator("text=선앤선 주식회사 >> visible=true").count())
