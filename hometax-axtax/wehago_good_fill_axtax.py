"""위하고 매입매출전표(SABK0103) — 자동전표에서 온 공제 카드·현금 매입 줄(유형 57·61)의 빈 품명을 거래처명으로 채운다.

사용자 2026-12-05: 매입 품명 = 거래처명, 이미 보낸 것은 '빈칸만 채우기'(품명이 다른 줄은 손대지 않음).
쓰기 동작: 인자 없이 = 미리보기(줄 수만), --apply = 실제(품명 칸 → Enter 하면 바로 저장). --limit N = 회사마다 N줄만(첫 시험용).
기간: 법인 10월~, 개인 7월~ 12월까지 한 달씩 조회(wehago_autoslip_send_axtax START_MONTH). 화면지도 섹션 23.
실행: python -I -u wehago_good_fill_axtax.py [--rows 7 11 ...] [--apply] [--limit 1]
"""
import argparse, calendar, datetime, json, re, sys
from playwright.sync_api import sync_playwright
sys.path.insert(0, r"C:\hometax-axtax")  # python -I 는 스크립트 폴더를 안 넣음
import wehago_autoslip_send_axtax as w

MENU = "SABK0103"
G = "Grids.getActiveGrid()"
YEAR = datetime.date.today().year
ROWS = [7, 11, 12, 16, 28, 29, 38, 69, 72]  # 2026-12-05 조사에서 빈 품명이 있던 곳(71번은 0줄)
OUT = rf"C:\hometax-axtax\품명채우기_{'{tag}'}_{datetime.date.today():%Y%m%d}.txt"


def cancel_cfg(sa):
    """'화면구성'·'품명도움' 창이 뜨면 취소 버튼으로 닫는다(Esc 키 금지)."""
    if sa.get_by_text("기본화면구성").filter(visible=True).count():
        b = sa.get_by_role("button", name="취소", exact=True).filter(visible=True)
        if b.count() == 1:
            b.click(); sa.wait_for_timeout(600)
    b2 = sa.get_by_role("button", name="취소(esc)").filter(visible=True)
    if b2.count() == 1:
        b2.click(); sa.wait_for_timeout(600)


def goto_screen(sa):
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(800)
    link = sa.locator(f"a#{MENU}")
    for i in range(1, 10):  # 사이드바 묶음을 차례로 펼쳐 메뉴를 찾는다
        if link.filter(visible=True).count():
            break
        mb = sa.locator(f"a#menu_{i}")
        if mb.count():
            mb.first.click(); sa.wait_for_timeout(1200)
    if not link.filter(visible=True).count():
        raise w.Fail("매입매출전표입력 메뉴를 못 찾음")
    link.filter(visible=True).first.click(); sa.wait_for_timeout(5000)
    cancel_cfg(sa)
    if MENU not in sa.url:
        raise w.Fail("매입매출전표입력 화면으로 못 옮김")
    b = sa.locator("button:visible, a:visible, span:visible", has_text=re.compile(r"^\s*기간\s*$"))
    if b.count():  # 회사에 따라 '월별' 조회로 열림 → '기간' 으로
        b.first.click(); sa.wait_for_timeout(1000)


def query(sa, m):
    last = calendar.monthrange(YEAR, m)[1]
    boxes = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(rf"^{YEAR}\.")))
    if boxes.count() != 2:
        raise w.Fail(f"기간 칸 {boxes.count()}개")
    for i, md in ((0, f"{m:02d}01"), (1, f"{m:02d}{last}")):
        boxes.nth(i).click(); sa.keyboard.type(md, delay=60); sa.keyboard.press("Tab"); sa.wait_for_timeout(400)
    shown = boxes.locator(".fakeinput").all_inner_texts()
    if shown != [f"{YEAR}.{m:02d}.01", f"{YEAR}.{m:02d}.{last}"]:
        raise w.Fail(f"기간 칸 확인 실패 {shown}")
    with sa.expect_response(lambda r: r.url.split("?")[0].endswith("/smarta/sabk0103/")
                            and r.request.method == "GET", timeout=30000) as rr:
        sa.locator("button:visible", has_text="조회").first.click()
    rows = json.loads(rr.value.body())["resultData"]  # 바로 읽는다(늦으면 응답이 지워짐)
    sa.wait_for_timeout(2500)  # 국세청·위하고 보호: 조회 사이 쉼
    return rows


def targets(rows):
    """자동전표(sq_sbguid)에서 온 공제(57·61) 줄 중 품명 빈칸·거래처명 있는 줄."""
    return [r for r in rows if str(r.get("ty_mth2")) in ("57", "61") and r.get("sq_sbguid")
            and not str(r.get("nm_good") or "").strip() and str(r.get("nm_trade") or "").strip()]


def fill(sa, r):
    """그 줄 품명 칸에 거래처명 → Enter(저장). 첫 키는 편집칸 여는 데 먹힘 → x 로 열고 지운 뒤 넣는다."""
    i = sa.evaluate(f"()=>{{const d={G}.getDataProvider();for(let i=0;i<d.getRowCount();i++) "
                    f"if(d.getValue(i,'sq_acttax1')=={int(r['sq_acttax1'])}) return i;return -1}}")
    if i < 0:
        raise w.Fail("고칠 줄을 그리드에서 못 찾음")
    sa.evaluate(f"()=>{G}.setCurrent({{dataRow:{i},column:'nm_good'}})"); sa.wait_for_timeout(500)
    cur = sa.evaluate(f"()=>{{const c={G}.getCurrent();return [c.dataRow,c.column]}}")
    if cur != [i, "nm_good"]:
        raise w.Fail(f"현재 칸이 대상이 아님 {cur}")
    name = str(r["nm_trade"]).strip()
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    sa.evaluate("()=>document.activeElement.select&&document.activeElement.select()")
    sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(name); sa.wait_for_timeout(250)
    if sa.evaluate("()=>document.activeElement.value") != name:
        raise w.Fail("입력칸 값 확인 실패")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
    cancel_cfg(sa)


def run_firm(ctx, main, t, apply, limit):
    idx, kind, firm, bizno = t
    sa = w.open_smarta(ctx, main, bizno, firm)
    try:
        sa.wait_for_timeout(2000)
        goto_screen(sa)
        found = done = bad = 0
        for m in range(w.START_MONTH[kind], 13):
            todo = targets(query(sa, m))
            found += len(todo)
            if not apply or not todo:
                continue
            if limit:
                todo = todo[:max(0, limit - done)]
            if not todo:
                continue
            for r in todo:
                fill(sa, r); done += 1
            after = {x["sq_acttax1"]: x for x in query(sa, m)}  # 다시 조회해서 확인
            bad += sum(1 for r in todo if str(after.get(r["sq_acttax1"], {}).get("nm_good") or "").strip() != str(r["nm_trade"]).strip())
        return f"빈 품명 {found}줄" + (f", 채움 {done}줄, 다시 조회해 안 맞는 줄 {bad}" if apply else " (미리보기)")
    finally:
        if not sa.is_closed():
            sa.close()


def selftest():
    rows = [dict(ty_mth2=57, sq_sbguid="g", nm_good="", nm_trade="가게"),
            dict(ty_mth2=61, sq_sbguid="g", nm_good=None, nm_trade="가게"),
            dict(ty_mth2=57, sq_sbguid="g", nm_good="다른", nm_trade="가게"),   # 다름 → 손대지 않음
            dict(ty_mth2=3, sq_sbguid="g", nm_good="", nm_trade="가게"),       # 불공제
            dict(ty_mth2=57, sq_sbguid=None, nm_good="", nm_trade="가게"),     # 손입력
            dict(ty_mth2=57, sq_sbguid="g", nm_good="", nm_trade=" ")]         # 거래처 없음
    assert len(targets(rows)) == 2
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", type=int, nargs="*", default=ROWS)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    tl = [t for t in w.load_targets(set(a.rows))]
    out = OUT.format(tag="실제" if a.apply else "미리보기")
    print(f"대상 {len(tl)}곳 / {'실제' if a.apply else '미리보기'} / 결과 {out}", flush=True)
    with sync_playwright() as p, open(out, "w", encoding="utf-8") as f:
        ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 멈춤")
        for t in tl:
            try:
                msg = run_firm(ctx, mains[0], t, a.apply, a.limit)
            except w.Fail as e:
                msg = f"멈춤: {e}"
            except Exception as e:
                msg = f"오류: {str(e).splitlines()[0][:120]}"
            print(f"[명단 {t[0]}번] {msg}", flush=True)
            f.write(f"{t[0]}\t{t[2]}\t{msg}\n"); f.flush()


if __name__ == "__main__":
    main()
