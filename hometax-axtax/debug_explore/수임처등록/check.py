"""생성 전 칸 값 전부 읽기(주민번호·수신자 칸은 읽지 않음) + 캡처."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    for ph in ("회사명을", "대표자명을", "사업자등록번호를", "법인등록번호를", "나머지 주소", "업태를", "업종을", "업종코드를"):
        e = m.locator(f"input[placeholder^='{ph}'] >> visible=true"); print(ph, "→", e.first.input_value() if e.count() else "(칸 없음)")
    print("주소 →", m.locator("input[placeholder^='주소검색을'] >> visible=true").first.input_value())
    for lab in ("회사구분", "서비스 제공형태", "수임일자", "개업년월일", "기수 회계기간", "인사연도"):
        r = m.locator(f"tr:has(th:has-text('{lab}'))").first
        vals = [x for x in r.locator("td").first.inner_text().split("\n") if x.strip()]
        ins = r.locator("input >> visible=true"); iv = [ins.nth(i).input_value() for i in range(ins.count())]
        print(lab, "→", vals[:6], iv)
    ai = m.locator("text=AI 수임등록 진행하기 >> visible=true").first
    print("AI 수임등록 체크:", m.evaluate("()=>{const l=[...document.querySelectorAll('label,span')].find(e=>e.innerText.trim()==='AI 수임등록 진행하기');const c=l&&(l.closest('label')||l.parentElement).querySelector('input[type=checkbox]');return c?c.checked:'못찾음'}"))
    m.screenshot(path=r"debug_explore\수임처등록\ready.png")
