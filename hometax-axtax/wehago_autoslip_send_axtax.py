# -*- coding: utf-8 -*-
"""위하고 SmartA — 자동전표처리 최종수집 일자 확인 + 미전송 확정가능분 '전표전송' (화면지도.md 섹션 23).
명령: "자동전표 전송" — 명단 = 김은정 부가세신고 거래처.xlsx (B열 법인/개인), 한미식품 제외.
기간: 법인 10월~, 개인 7월~ (사용자 지정 2026-12-04).

⚠ 전표전송은 쓰기. 지금 단계는 --survey(조회만): 항목 카드별 최종수집일·기간·건수 → 자료 있는 항목만 표시.
준비: 9333 크롬에서 위하고 로그인, 메인(wehago.com/#/main) 탭 하나.
사용:  python -I wehago_autoslip_send_axtax.py --survey            명단 전체 조회만
       python -I wehago_autoslip_send_axtax.py --survey --rows 3   명단 3번째 줄만
       python -I wehago_autoslip_send_axtax.py --selftest
결과 파일: C:\\hometax-axtax\\자동전표전송_현황_YYYYMMDD.txt (상호 들어 있음 — PC 안에만)
위하고 Esc 키는 절대 쓰지 않는다.
"""
import sys, re, time, random, argparse, datetime
import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 부가세신고 거래처.xlsx"
EXCLUDE = ["한미식품"]
START_MONTH = {"법인": 10, "개인": 7}


class Fail(Exception):
    pass


def load_targets(rows):
    """(번호, 구분, 상호, 사업자번호) — B열 법인/개인, C열 상호, D열 사업자번호 10자리."""
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).worksheets[0]
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        name = str(r[2] or "").strip()
        kind = str(r[1] or "").strip()
        if len(biz) != 10 or kind not in START_MONTH or any(x in name.replace(" ", "") for x in EXCLUDE):
            continue
        if rows and i not in rows:
            continue
        out.append((i, kind, name, biz))
    return out


def parse_card(text):
    """카드 글씨 → (항목, 구분, 최종수집일, 기간, 건수). 자료 없으면 날짜 None."""
    t = re.sub(r"\s+", " ", text).strip()
    item = t.split(" ")[0]
    side = re.search(r"(매출|매입)\s*\d+\s*건", t)
    cnt = re.search(r"(\d+)\s*건", t)
    d = re.findall(r"\d{4}\.\d{2}\.\d{2}", t)
    return (item, side.group(1) if side else "", d[0] if d else None,
            f"{d[1]}~{d[2]}" if len(d) >= 3 else "", int(cnt.group(1)) if cnt else 0)


def is_login(pg):
    return (pg.locator("input[type=password]:visible").count() > 0
            and pg.get_by_role("button", name="로그인").locator("visible=true").count() > 0)


def norm(s):
    """상호 비교용: 괄호 안 (재)(주)[본점] 등·공백·기호 제거."""
    s = re.sub(r"[（(\[［][^)）\]］]*[)）\]］]", "", str(s))
    return re.sub(r"[\s㈜\-·.,]", "", s.replace("주식회사", "")).lower()


def pick_quick(main, biz, name):
    """'회계' 버튼이 여럿이면(같은 사업자번호로 본점·지점·정리용 회사) 상호가 맞는 줄 하나만. 아니면 Fail."""
    btns = main.locator("button.btn_quick:visible", has_text="회계")
    n = btns.count()
    if n == 1:
        return btns.first
    hit = []
    for i in range(n):
        row = btns.nth(i).evaluate("e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}")
        first = re.split(r"\d{3}-\d{2}-\d{5}", row)[0]
        if norm(first) == norm(name):
            hit.append((i, "김은정" in row))
    if len(hit) > 1:  # 같은 이름이 둘 이상이면 담당자 꼬리표 '김은정' 붙은 줄만
        hit = [h for h in hit if h[1]]
    hit = [h[0] for h in hit]
    if len(hit) != 1:
        raise Fail(f"검색 결과 '회계' 버튼 {n}개, 상호 맞는 줄 {len(hit)}개")
    return btns.nth(hit[0])


def open_smarta(ctx, main, biz, name):
    """wehago_collect_axtax.run_one 앞부분 복사 — 메인 검색 → '회계' → SmartA 새 탭."""
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    promo = main.locator("button.mainDialog2__close:visible")
    if promo.count():
        promo.first.click(); main.wait_for_timeout(1000)
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = pick_quick(main, biz, name)
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(1000)
    return sa


def survey(sa):
    cards = sa.locator("a.data_svc_card")
    sa.wait_for_timeout(2000)
    if not cards.count():  # 첫 화면에 카드가 없는 회사가 있다 — 시연대로 전체메뉴 → menu_1
        if not sa.locator("a#menu_1:visible").count():
            sa.locator("button#allmenu").first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#menu_1").first.click()
    for _ in range(10):
        if cards.count():
            break
        sa.wait_for_timeout(1000)
    if not cards.count():
        raise Fail("항목 카드 없음 (자동전표 수집 및 미처리 현황 화면이 아님)")
    return [parse_card(t) for t in cards.all_inner_texts()]


# ── 전표전송: 전자세금계산서(SAAC0103)·전자계산서(SAAC0104) ─────────────────────────
# 상태 열 ty_jungstat: 1=확정가능, 2=전표확정 (2026-12-04 명단 15번 확인). 확정가능 줄만 체크해서 보낸다.
SIMPLE = {"전자세금계산서": "saac0103/jungsang", "전자계산서": "saac0104/jungsang"}


def mask(t):
    return re.sub(r"\d", "9", re.sub(r"\s+", " ", t or "")).strip()[:80]


def click_dialog(sc, text_re, must=None, secs=8):
    """떠 있는 버튼 중 글씨가 text_re 인 것 하나를 누른다. 창 글씨(숫자 가림)를 돌려준다."""
    for _ in range(secs * 2):
        b = sc.locator("button:visible", has_text=re.compile(text_re))
        if b.count():
            break
        sc.wait_for_timeout(500)
    else:
        raise Fail(f"'{text_re}' 버튼이 안 뜸")
    if b.count() != 1:
        raise Fail(f"'{text_re}' 버튼 {b.count()}개")
    box = b.first.evaluate("e=>{let n=e;for(let i=0;i<6&&n;i++){n=n.parentElement;if(n&&n.innerText.length>15)break}return n?n.innerText:''}")
    if must and must not in box:
        raise Fail(f"예상과 다른 창: {mask(box)}")
    b.first.click(); sc.wait_for_timeout(1500)
    return mask(box)


def set_start(sc, mmdd):
    f = sc.locator("div.period_wrap .fake_inputbox:visible")
    if f.count() != 2:
        raise Fail(f"기간 칸 {f.count()}개")
    f.first.click(); sc.wait_for_timeout(400)
    sc.keyboard.type(mmdd); sc.keyboard.press("Enter"); sc.wait_for_timeout(800)
    got = sc.locator("div.period_wrap").first.inner_text()
    if f".{mmdd[:2]}.{mmdd[2:]}" not in got:
        raise Fail(f"시작일이 안 바뀜 ({mask(got)})")


def query(sc, part):
    with sc.expect_response(lambda r: part in r.url, timeout=20000):
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    sc.wait_for_timeout(1500)
    sc.locator("#GRID_TOP").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(300)  # 그리드를 active 로
    return sc.evaluate("""()=>{const g=Grids.getActiveGrid(); if(!g) return null;
        const r=[]; for(let i=0;i<g.getItemCount();i++) if(String(g.getValue(i,'ty_jungstat'))==='1') r.push(i);
        return {n:g.getItemCount(), ok:r}}""")


def send_simple(ctx, sa, item, side, mmdd, apply):
    cards = sa.locator("a.data_svc_card")
    hit = [k for k, t in enumerate(cards.all_inner_texts()) if parse_card(t)[:2] == (item, side)]
    if len(hit) != 1:
        raise Fail(f"{item}{side} 카드 {len(hit)}개")
    card = cards.nth(hit[0])
    with ctx.expect_page(timeout=20000) as np:
        card.click()
    sc = np.value
    try:
        sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        if is_login(sc):
            raise SystemExit("로그인 화면 — 중단")
        set_start(sc, mmdd)
        q = query(sc, SIMPLE[item])
        if q is None:
            raise Fail("그리드를 못 잡음")
        n = len(q["ok"])
        if not n:
            return f"{item}{side} 확정가능 0줄"
        sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); ids.forEach(i=>g.checkRow(i,true,false,true))}", q["ok"])
        chk = sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length")
        if chk != n:
            raise Fail(f"체크 {chk}줄 ≠ 확정가능 {n}줄 — 멈춤")
        if not apply:
            sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
            return f"{item}{side} 확정가능 {n}줄 (dry: 체크만 하고 풂)"
        sc.locator("button#TRANS:visible").click()
        msgs = [click_dialog(sc, r"^\s*전표전송\(Tab\)\s*$"), click_dialog(sc, r"^\s*확인\s*$")]
        left = len(query(sc, SIMPLE[item])["ok"])
        return f"{item}{side} 확정가능 {n}줄 전송 → 남은 확정가능 {left}줄 | 창: {' / '.join(msgs)}"
    finally:
        if not sc.is_closed():
            sc.close()


def selftest():
    assert parse_card("전자세금계산서 수집한 데이터가 없습니다. 매출 0건") == ("전자세금계산서", "매출", None, "", 0)
    assert parse_card("전자세금계산서 2026.12.04 2026.11.20~ 2026.11.20 매입 1건") == (
        "전자세금계산서", "매입", "2026.12.04", "2026.11.20~2026.11.20", 1)
    assert parse_card("통장 2026.12.04 2026.11.17~ 2026.12.02 58건") == ("통장", "", "2026.12.04", "2026.11.17~2026.12.02", 58)
    assert norm("（재）한국대학봉사회") == norm("(재)한국대학봉사회 ") == "한국대학봉사회"
    assert norm("[본점] 세무법인 역삼") == norm("세무법인역삼") != norm("세무법인 역삼(본지점통합)") + "x"
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--survey", action="store_true")
    ap.add_argument("--dry", action="store_true", help="전송 미리보기: 확정가능 줄 체크까지만")
    ap.add_argument("--apply", action="store_true", help="실제 전송 (사람이 '실제 전송' 한 뒤)")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if a.survey + a.dry + a.apply != 1:
        raise SystemExit("--survey / --dry / --apply 중 하나")
    targets = load_targets(set(a.rows))
    tag = "현황" if a.survey else "미리보기" if a.dry else "전송결과"
    out = rf"C:\hometax-axtax\자동전표전송_{tag}_{datetime.date.today():%Y%m%d}.txt"
    print(f"대상 {len(targets)}곳 / {tag} / 결과 {out}")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p, open(out, "w", encoding="utf-8") as f:
        f.write("번호\t구분\t상호\t항목\t매출매입\t최종수집일\t기간\t건수\n")
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        for k, (idx, kind, name, biz) in enumerate(targets):
            if k:
                time.sleep(random.uniform(2, 5))
            sa = None
            try:
                sa = open_smarta(ctx, mains[0], biz, name)
                cards = survey(sa)
                has = [c for c in cards if c[4] > 0]
                if not a.survey and has:
                    mmdd = f"{START_MONTH[kind]:02d}01"
                    res = []
                    for c in has:
                        if c[0] in SIMPLE and c[1]:
                            try:
                                res.append(send_simple(ctx, sa, c[0], c[1], mmdd, a.apply))
                            except Fail as e:
                                res.append(f"{c[0]}{c[1]} 멈춤: {e}")
                        else:
                            res.append(f"{c[0]}{c[1]} {c[4]}건 — 아직 코드 없음(사람)")
                    for r_ in res:
                        f.write(f"{idx}\t{kind}\t{name}\t결과\t\t\t\t{r_}\n")
                    print(f"[명단 {idx}번] {kind} " + " | ".join(res), flush=True)
                    continue
                for c in cards:
                    f.write(f"{idx}\t{kind}\t{name}\t{c[0]}\t{c[1]}\t{c[2] or ''}\t{c[3]}\t{c[4]}\n")
                msg = f"{kind} 자료있는 항목 {len(has)}개: " + ", ".join(f"{c[0]}{c[1]} {c[4]}건(최종 {c[2]})" for c in has) if has else f"{kind} 처리할 자료 없음 — 건너뜀"
            except SystemExit:
                raise
            except Fail as e:
                msg = f"건너뜀: {e}"
            except Exception as e:
                msg = f"오류: {str(e).splitlines()[0][:120]}"
            finally:
                if sa and not sa.is_closed():
                    sa.close()  # SmartA 탭은 거래처마다 닫는다
            f.flush()
            print(f"[명단 {idx}번] {msg}", flush=True)


if __name__ == "__main__":
    main()
