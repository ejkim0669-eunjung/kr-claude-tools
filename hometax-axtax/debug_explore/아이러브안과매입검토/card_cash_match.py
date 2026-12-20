# -*- coding: utf-8 -*-
"""아이러브안과의원 홈택스 카드·현금영수증 ↔ 위하고 매입매출장(매출) 1~12월 대조 — wehago_card_cash_match_axtax.py 함수 그대로.
그 명령이 안과를 못 도는 이유: 명단에 없음, 홈택스 카드 파일이 _1기/_2기 로 나뉨, 같은 번호 회사 둘('(급여)' 카드).
→ 기별 파일을 표준 이름으로 임시 폴더에 복사해 읽고 달별로 합침, '회계' 버튼은 줄 글자 '아이러브안과의원 139-99-61707' 로 고름.
결과: 바탕화면\\홈택스_조회결과\\아이러브안과의원\\홈택스_위하고_대조.xls (읽기만, 2026-12-19)"""
import sys, os, re, shutil, tempfile
ROOT = r"C:\hometax-axtax"; sys.path.insert(0, ROOT); sys.stdout.reconfigure(encoding="utf-8")
import wehago_card_cash_match_axtax as m
from playwright.sync_api import sync_playwright
NAME, BIZ = "아이러브안과의원", "1399961707"
FOLDER = os.path.join(m.OUT_ROOT, NAME)
ROWTXT = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"

def pick(main, label, name=None):   # 회계용 카드 하나('(급여)' 카드 뺌)
    b = main.locator("button.btn_quick:visible", has_text=label)
    hit = [i for i in range(b.count()) if re.match(r"\s*아이러브안과의원\s+139-99-61707", b.nth(i).evaluate(ROWTXT))]
    if len(hit) != 1: raise m.Fail(f"맞는 '회계' 줄 {len(hit)}개")
    return b.nth(hit[0])
m.pick_quick = pick

def main():
    months = [f"2026-{k:02d}" for k in range(1, 13)]
    ht, notes = {"card": {}, "pg": {}, "cash": None}, []
    with tempfile.TemporaryDirectory() as tmp:
        for ki in ("1기", "2기"):
            d = os.path.join(tmp, ki); os.makedirs(d)
            for std, f in ((m.CARD_PNG, f"신용카드판매대행매출_{ki}.png"), (m.CARD_FILE, f"신용카드판매대행_신용카드제로페이매출_{ki}.xls"),
                           (m.PG_FILE, f"신용카드판매대행_판매결제대행매출_{ki}.xls")):
                if os.path.exists(os.path.join(FOLDER, f)): shutil.copy(os.path.join(FOLDER, f), os.path.join(d, std))
            if not os.path.exists(os.path.join(d, m.CARD_PNG)): raise SystemExit(f"홈택스 카드 {ki} 조회 없음 — 멈춤")
            r, n = m.read_hometax(d, tmp)
            for k in ("card", "pg"):
                dup = set(ht[k]) & set(r[k])
                if dup: raise SystemExit(f"{k} {ki} 달이 겹침 {sorted(dup)} — 멈춤")
                ht[k].update(r[k])
            notes += [f"{ki}: {x}" for x in n if "현금영수증" not in x]
        cash = os.path.join(FOLDER, m.CASH_FILE)
        if os.path.exists(cash):
            ht["cash"] = m.monthly(*(lambda rows: (rows, m.col(rows, "거래년월"), m.col(rows, "총금액"), "총합계"))(m.read_rows(cash, tmp)))
        else: notes.append("홈택스 현금영수증 미조회")
        with sync_playwright() as p:
            ctx = p.chromium.connect_over_cdp(m.CDP).contexts[0]
            mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
            if len(mains) != 1: raise SystemExit(f"위하고 메인 탭 {len(mains)}개")
            rows, post = m.query_wehago(ctx, mains[0], BIZ)
        if post.get("ym_insa") != "2026": raise SystemExit(f"SmartA 회계연도 {post.get('ym_insa')}")
        wh = m.sum_wehago(rows, months)
        out = m.build_rows(months, ht, wh)
        m.save_result(FOLDER, NAME, out, notes, tmp, None)
    diff = [(r[0], "카드" if r[5] else "", "현금" if r[8] else "") for r in out if (r[5] or 0) or (r[8] or 0)]
    print(f"[{NAME}] 저장 {os.path.join(FOLDER, m.RESULT_NAME)}")
    print(f"차이 있는 달 {len(diff)}개:", [f"{a} {b}{c}".strip() for a, b, c in diff])
    for r in out: print(r[0], "카드 차이", m.dig(r[5]) if hasattr(m, "dig") else bool(r[5]), "| 현금 차이", m.dig(r[8]) if hasattr(m, "dig") else bool(r[8]))
    return out

if __name__ == "__main__":
    main()
