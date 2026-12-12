"""대광건화 통장(SAAC0107) 화면 조사 — 읽기만. 버튼·탭 글씨, 통장 카드(최종수집일·건수)만 출력. 계좌번호·금액 출력 안 함."""
import sys, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_cash_match_axtax as wm
import wehago_autoslip_send_axtax as au
from playwright.sync_api import sync_playwright

biz = [b for n, bs in wm.name_to_biz(wm.load_config()[0]["list"]).items() if "대광건화" in n for b in bs]
assert len(biz) == 1, len(biz)
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(wm.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = au.open_smarta(ctx, main, biz[0], "(주)대광건화")
    sc = None
    try:
        cards = au.survey(sa)
        print("카드:", [c for c in cards if c and c[0] == "통장"])
        loc = sa.locator("a.data_svc_card")
        hit = [k for k, t in enumerate(loc.all_inner_texts()) if au.parse_card(t)[0] == "통장"]
        with ctx.expect_page(timeout=20000) as np:
            loc.nth(hit[0]).click()
        sc = np.value
        sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        print("주소:", sc.url.split("?")[0][-60:])
        dlg = sc.locator(".WSC_LUXDraggableDialog:visible, [class*=Dialog]:visible")
        print("떠 있는 창 수:", dlg.count(), [re.sub(r"\d", "9", t)[:60] for t in dlg.all_inner_texts()[:3]])
        btns = sc.locator("button:visible, a.btn:visible")
        print("버튼:", sorted({re.sub(r"\s+", " ", t).strip() for t in btns.all_inner_texts() if t.strip() and not re.search(r"\d{4,}", t)}))
        print("버튼 id:", sorted({i for i in sc.eval_on_selector_all("button:visible", "e=>e.map(x=>x.id)") if i}))
        print("계좌 선택칸 수:", sc.locator("select:visible").count(), "계좌 수:", sc.locator("select:visible option").count())
        print("기간:", re.sub(r"\s+", " ", sc.locator("div.period_wrap").first.inner_text())[:40])
        ok = sc.locator("button#confirm:visible")
        if ok.count() and "데이터가 없습니다" in sc.locator("body").inner_text():
            ok.first.click(); sc.wait_for_timeout(1000)   # 안내 창 닫기만
        col = sc.locator("button#collect:visible")
        print("#collect 글씨:", col.all_inner_texts())
        before = set(sc.locator("li:visible, a:visible, button:visible").all_inner_texts())
        col.first.click(); sc.wait_for_timeout(1500)       # 메뉴 열기만 (항목은 안 누름)
        after = [t for t in sc.locator("li:visible, a:visible, button:visible").all_inner_texts() if t not in before]
        print("기능 메뉴에 새로 보인 것:", [re.sub(r"\s+", " ", t).strip()[:40] for t in after if t.strip()])
        txt = sc.locator("body").inner_text()
        print("업로드 낱말:", sorted(set(re.findall(r"[가-힣A-Za-z]*(?:업로드|불러오기|엑셀|등록)[가-힣]*", txt))))
    finally:
        if sc:
            sc.close()
        sa.close()
