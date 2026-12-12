# 읽기: 경조 미지급금 20줄 체크(그리드 API) → '코드변환' 창 열어 입력칸·버튼 구조 읽기 → 창 X 로 닫고 체크 해제. 저장 요청 감시
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "에이블투앤티포"
D = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    writes = []
    sa.on("request", lambda r: writes.append(r.method + " " + r.url.split("?")[0][-60:]) if r.method in ("PUT", "DELETE") or (r.method == "POST" and "search" not in r.url) else None)
    G = W.show_period(sa, "0101", "0630")
    h = [i for i, g in enumerate(G) if str(g.get("cd_acctit")) == "25300" and str(g.get("nm_remark") or "")[:3] in ("조의금", "축의금")]
    print("대상", len(h))
    print(sa.evaluate("() => { const g=Grids.getActiveGrid(); return ['checkRow','checkItem','checkRows','getCheckedRows','getCheckedItems','getItemIndex','checkAll'].map(f=>f+':'+(typeof g[f])); }"))
    sa.evaluate(f"() => {{ const g=Grids.getActiveGrid(); for (const r of {h}) g.checkRow(r, true); }}"); sa.wait_for_timeout(800)
    print("체크된", sa.evaluate("() => Grids.getActiveGrid().getCheckedRows().length"))
    print("아래 글", sa.locator("text=선택됨").all_inner_texts()[:2])
    sa.locator("button#Trans").filter(visible=True).first.click(); sa.wait_for_timeout(2000)
    sa.screenshot(path=os.path.join(D, "11_코드변환창.png"))
    print(sa.evaluate("""() => [...document.querySelectorAll('input')].filter(e=>e.offsetParent && e.type!=='password' && e.getBoundingClientRect().y>100 && e.getBoundingClientRect().y<450 && e.getBoundingClientRect().x>500).map(e=>[e.id, e.className.slice(0,30), Math.round(e.getBoundingClientRect().x), Math.round(e.getBoundingClientRect().y), e.placeholder||''])"""))
    print(sa.evaluate("""() => [...document.querySelectorAll('span.fakeinput')].filter(e=>e.offsetParent).map(e=>[e.innerText.trim(), Math.round(e.getBoundingClientRect().x), Math.round(e.getBoundingClientRect().y)])"""))
    print(sa.evaluate("""() => [...document.querySelectorAll('button')].filter(e=>e.offsetParent && e.getBoundingClientRect().y>820).map(e=>[e.innerText.trim(), e.id, e.className.slice(0,40), Math.round(e.getBoundingClientRect().x)])"""))
    # 닫기: 창 오른쪽 위 X 또는 '취소'
    b = [x for x in sa.locator("button").filter(visible=True).all() if x.inner_text().strip() == "취소"]
    print("취소 버튼", len(b))
    if b: b[-1].evaluate("e=>e.click()"); sa.wait_for_timeout(1200)
    sa.evaluate("() => { const g=Grids.getActiveGrid(); g.checkAll ? g.checkAll(false) : null; }"); sa.wait_for_timeout(500)
    print("닫은 뒤 체크", sa.evaluate("() => Grids.getActiveGrid().getCheckedRows().length"), "| 저장 요청", writes)
