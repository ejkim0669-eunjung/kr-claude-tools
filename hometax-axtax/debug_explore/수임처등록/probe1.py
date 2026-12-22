"""읽기만: 위하고 메인 검색칸에 사업자번호 넣고 Enter → 보이는 결과 글자. 입력칸 값은 읽지 않음."""
import os, re, sys, time
sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b = p.chromium.connect_over_cdp(CDP); ctx = b.contexts[0]
    m = wehago_main(ctx)
    box = m.get_by_placeholder(re.compile(SEARCH_PH)).first
    box.fill(sys.argv[1]); box.press("Enter"); time.sleep(3)
    txt = m.inner_text("body")
    k=sys.argv[2]; print(k, "보임:", k in txt.replace(" ", ""), "| 결과없음 문구:", [w for w in ("검색 결과가 없", "결과가 없습니다", "없습니다") if w in txt])
    i = txt.replace(" ", "").find(k); print(txt.replace(" ", "")[max(0,i-80):i+120] if i >= 0 else txt[:600])
    # 버튼·메뉴 글자(수임처 등록 위치 찾기)
    btns = m.evaluate("""()=>[...document.querySelectorAll('button,a')].filter(e=>e.offsetParent).map(e=>e.innerText.trim()).filter(t=>t&&t.length<20)""")
    print("버튼:", sorted(set(b for b in btns if re.search("수임|등록|추가|회사", b))))
