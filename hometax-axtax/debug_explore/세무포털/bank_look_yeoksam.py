# 본점 세무법인 역삼 통장(SAAC0107) 계좌별 자료 보기(읽기만) — 응답 json 저장, 계좌번호는 가림
import sys, re, json, collections as C
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = r"C:\hometax-axtax\debug_explore\세무포털\통장_본점.json"
mask = lambda s: re.sub(r"\d[\d-]{5,}\d", "[계좌]", s)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "smarta/account" in x.url and x.title().endswith(" - 세무법인 역삼")]
    assert len(sa) == 1, len(sa); sa = sa[0]
    if sa.locator("input[type=password]").count(): raise SystemExit("로그인 화면")
    sa.bring_to_front()
    m = re.search(r"/account/([A-Z]{4}\d{4})", sa.url).group(1)
    with sa.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=40000) as rr:
        sa.evaluate(f"() => {{ location.hash = location.hash.replace('{m}', 'SAAC0107'); }}")
    sa.wait_for_timeout(3000)
    for b in sa.locator("#confirm:visible").all(): pass
    print("기간", sa.locator("div.period_wrap").first.inner_text().replace("\n", " ") if sa.locator("div.period_wrap").count() else "?")
    sel = sa.locator("select:visible")
    opts = sel.first.locator("option").all_inner_texts() if sel.count() else []
    print("계좌", [mask(o) for o in opts])
    allr = {}
    for i in range(len(opts)):
        if i:
            with sa.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=40000) as rr:
                sel.first.select_option(index=i)
            sa.wait_for_timeout(2500)
        js = rr.value.json()
        rows = js if isinstance(js, list) else next((v for v in js.values() if isinstance(v, list)), js)
        allr[mask(opts[i])] = js
        print(i, mask(opts[i]), "응답 형", type(js).__name__, (list(js.keys())[:10] if isinstance(js, dict) else len(js)))
    json.dump(allr, open(OUT, "w", encoding="utf-8"), ensure_ascii=False)
    print("저장", OUT)
