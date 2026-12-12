"""대광건화 통장(SAAC0107) '기능' 메뉴 조사. sys.argv[1]=='load' 면 '엑셀서식 불러오기' 창을 열어 글·칸만 보고 취소(아무것도 안 올림)."""
import sys, re, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_cash_match_axtax as wm
import wehago_autoslip_send_axtax as au
from playwright.sync_api import sync_playwright

OUT = r"C:\hometax-axtax\서식"
biz = [b for n, bs in wm.name_to_biz(wm.load_config()[0]["list"]).items() if "대광건화" in n for b in bs]
assert len(biz) == 1, len(biz)
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(wm.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = au.open_smarta(ctx, main, biz[0], "(주)대광건화")
    sc = None
    try:
        au.survey(sa)
        loc = sa.locator("a.data_svc_card")
        hit = [k for k, t in enumerate(loc.all_inner_texts()) if au.parse_card(t)[0] == "통장"]
        with ctx.expect_page(timeout=20000) as np:
            loc.nth(hit[0]).click()
        sc = np.value
        sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        ok = sc.locator("button#confirm:visible")
        if ok.count() and "데이터가 없습니다" in sc.locator("body").inner_text():
            ok.first.click(); sc.wait_for_timeout(1000)
        sc.locator("button#collect:visible").first.click(); sc.wait_for_timeout(1500)
        if len(sys.argv) > 1 and sys.argv[1] == "load":
            it = sc.locator("li:visible, a:visible, button:visible").filter(has_text=re.compile(r"^\s*엑셀서식 불러오기\s*$"))
            it.last.click(); sc.wait_for_timeout(2000)
            dl_ = sc.locator("[class*=Dialog]:visible, [role=dialog]:visible")
            print("창 수:", dl_.count())
            for k in range(dl_.count()):
                print(" 창 글:", re.sub(r"\d{4,}", "#", dl_.nth(k).inner_text())[:500])
                print(" 버튼:", [t.strip() for t in dl_.nth(k).locator("button:visible").all_inner_texts()])
                print(" select:", dl_.nth(k).locator("select").count(), "옵션 수:", dl_.nth(k).locator("select option").count(),
                      " input file:", dl_.nth(k).locator("input[type=file]").count())
            print("화면 전체 file 입력칸:", sc.locator("input[type=file]").count())
            cancel = dl_.last.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$"))
            if cancel.count():
                cancel.last.click(); print("취소로 닫음")
            raise SystemExit
        item = sc.locator("li:visible, a:visible, button:visible").filter(has_text=re.compile(r"^\s*엑셀서식 내려받기\s*$"))
        print("메뉴 항목 수:", item.count())
        item.last.click(); sc.wait_for_timeout(1500)   # 안내 창이 뜸
        dlg = sc.locator("[class*=Dialog]:visible, [role=dialog]:visible").filter(has_text="엑셀자료 반영 작업순서")
        btn = dlg.last.locator("button:visible", has_text="내려받기")
        print("안내 창 버튼:", [t.strip() for t in dlg.last.locator("button:visible").all_inner_texts()])
        try:
            with sc.expect_download(timeout=20000) as dl:
                btn.last.click()
            d = dl.value
            path = os.path.join(OUT, "위하고_통장_" + d.suggested_filename)
            d.save_as(path)
            print("받은 파일:", os.path.basename(path), os.path.getsize(path), "바이트")
        except Exception as e:
            print("내려받기 안 됨:", type(e).__name__)
            print("떠 있는 창:", [re.sub(r"\d{4,}", "#", t)[:200] for t in sc.locator("[class*=Dialog]:visible, [role=dialog]:visible").all_inner_texts()[:3]])
    finally:
        if sc:
            sc.close()
        sa.close()
