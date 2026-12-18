# 케이엔태경 위하고 자동전표 '통장'(SAAC0107) 2026 수집 거래 읽기 — ★읽기만(조회·계좌 바꾸기·필터 '전체'만) 2026-12-16
# 결과: bank_2026.json (계좌는 번호 대신 순번 — 계좌번호 저장·출력 안 함)
import os, sys, re, json, datetime
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, Fail, wehago_main, is_login, open_smarta
import wehago_autoslip_send_axtax as S
HERE = os.path.dirname(os.path.abspath(__file__))
ROWS = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
    r.push({d:String(v.da_sbook||''), sq:String(v.sq_sbook||''), st:String(v.ty_jungstat), dep:Number(v.deposit_amount)||0,
            wd:Number(v.withdraw_amount)||0, good:String(v.nm_good||'').trim(), sang:String(v.nm_sang_acctit||'').trim()})}
  return r}"""
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = wehago_main(ctx)
    with open_smarta(ctx, main, "4898802946") as sa:
        S.survey(sa)
        cards = sa.locator("a.data_svc_card")
        hit = [k for k, t in enumerate(cards.all_inner_texts()) if S.parse_card(t)[0] == "통장"]
        if len(hit) != 1:
            raise Fail(f"통장 카드 {len(hit)}개")
        with ctx.expect_page(timeout=20000) as np:
            cards.nth(hit[0]).click()
        sc = np.value
        try:
            sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
            if is_login(sc):
                raise SystemExit("로그인 화면 — 중단")
            bad = sc.locator(".WSC_LUXDraggableDialog:visible").filter(has_text="통장 이상 데이터 확인")
            if bad.count():
                if str(datetime.date.today().year) in bad.first.inner_text():
                    raise Fail("'통장 이상 데이터 확인' 창에 올해 자료 — 멈춤")
                bad.first.locator("button", has_text=re.compile(r"^\s*확인\s*$")).click(); sc.wait_for_timeout(1500)
            S.set_start(sc, "0101")
            sel = sc.locator("select:visible")
            if sel.count() != 1:
                raise Fail(f"계좌 선택칸 {sel.count()}개")
            with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
            sc.wait_for_timeout(2000)
            out = []
            n = sel.first.locator("option").count()
            for k in range(n):
                if k:
                    with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                        sel.first.select_option(index=k)
                    sc.wait_for_timeout(2000)
                S.bank_filter(sc, "전체")
                rows = sc.evaluate(ROWS) or []
                for r in rows: r["acct"] = k + 1
                out += rows
                print(f"계좌{k+1}: {len(rows)}줄")
        finally:
            sc.close()
json.dump(out, open(os.path.join(HERE, "bank_2026.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
print("합", len(out))
