# -*- coding: utf-8 -*-
"""명령: "지급명세서 작업" (2026-12-04 사용자 지정, 화면지도 섹션 19)
위하고 SmartA 4개 서식 마감 — 지급월에 12월이 있는 회사만 (4개 모두 같은 규칙, 사용자 지정).
  근로소득간이지급명세서(SWHM0101) 하반기만 / 사업소득지급명세서(연간집계표)(SWBU0111) /
  기타소득지급명세서(연간집계표)(SWET0108, 구분 0.거주자) / 이자배당원천징수영수증(SWET0105)
대상: '2026귀속 연말정산 및 지급명세서.xlsx' 시트 거래처. 이미 마감(버튼 '마감해제')이면 해제 후 다시 마감 (사용자 지정).
12월 판정: 근로 = 하반기 사람별 줄의 지급월(ym_pay) '12' / 사업·기타·이자배당 = 기간 2026.12~12 조회 줄 수.
  12월이 0건이면 01~12 로 한 번 더 읽어 연간 줄 수를 같이 적는다(읽기 자체 증명).
⚠ 쓰기 동작. --dry: 판정만, 마감·마감해제·사원불러오기 안 누름. 실제는 사람이 '실제 마감' 이라고 한 뒤에만.
  근로 실제: (마감돼 있고 12월 있음 → 마감해제) → 사원불러오기 → 확인 → 하반기 다시 읽어 12월 확인 → 마감 → 확인(enter) → 확인.
  --dry 의 근로 판정은 사원불러오기 전 저장된 줄 기준이다.
사용: python -I wehago_paystmt_close_axtax.py --dry [--sheets 1 3] [--screens SWHM0101 SWBU0111]
      python -I wehago_paystmt_close_axtax.py          (실제 마감)
2026-12-04 시험: 열기·기간 맞추기·조회 응답 읽기만 확인(도화기술·폴라멜로). 실제 마감 클릭 흐름은 시연 기록대로 썼고 아직 안 돌려 봄.
"""
import sys, os, re, time, argparse, datetime
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_payroll_check_axtax import CDP, LIST, close_popups, is_login
from wehago_paystmt_sheet_axtax import XLSX, norm, biz_of, card_norm, alive_dialogs, close_alerts

sys.stdout.reconfigure(encoding="utf-8")
Y = 2026
# 조회 응답 주소 조각 → 줄 목록 키 (2026-12-04 응답 확인)
QUERY = {"SWBU0111": ("/swbu0111/?", "grp_1"),
         "SWET0108": ("/swet0108/etempay/resident/", "grp_1"),
         "SWET0105": ("/swet0105/inter/receipt/", "list")}
SCREENS = {"SWHM0101": ("menu_1", "근로소득간이지급명세서"),
           "SWBU0111": ("menu_8", "사업소득지급명세서(연간집계표)"),
           "SWET0108": ("menu_8", "기타소득지급명세서(연간집계표)"),
           "SWET0105": ("menu_8", "이자배당원천징수영수증")}


def open_company(c, main, biz, want, scr):
    """wehago_paystmt_sheet_axtax.open_screen 복사 — 메뉴 묶음(menu_1/menu_8)을 화면별로 고른다. (sa, None) 또는 (None, 이유)."""
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = []
    for i in range(cards.count()):
        t = re.sub(r"\s+", " ", cards.nth(i).inner_text())
        mm = re.match(r"(.*?)\s*(\d{3})-(\d{2})-(\d{5})", t)
        if not mm or t.lstrip().startswith("[XXX]") or "사용안함" in t:
            continue
        if (biz.isdigit() and "".join(mm.groups()[1:]) == biz) or (not biz.isdigit() and card_norm(mm.group(1)) in (want, want + "점")):
            ok.append((cards.nth(i), card_norm(mm.group(1)), t))
    if len(ok) > 1:
        ok = [x for x in ok if "원천신고" in x[2]]
    if len(ok) != 1:
        return None, f"검색 결과에서 맞는 회사 {len(ok)}개 (카드 {cards.count()}개)"
    card, card_name = ok[0][0], ok[0][1]
    with c.expect_page(timeout=20000) as np:
        card.locator("button.btn_quick", has_text="급여").click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(1000)
    sa.card_name = card_name
    why = go_screen(sa, scr)
    if why:
        sa.close(); return None, why
    return sa, None


def go_screen(sa, scr, back=False):
    """SmartA 메뉴 화면에서 서식 열기. back=True 면 먼저 '뒤로'로 메뉴 화면에 돌아간다(시간 단축 — 회사 탭 재사용).
    열린 뒤 화면 맨 위 회사명이 카드 회사명과 같아야 함. 문제 없으면 None, 아니면 이유."""
    group, title = SCREENS[scr]
    if back:
        sa.go_back(); sa.wait_for_timeout(2500)
        if not sa.locator(f"a#{group}:visible").count():
            return "뒤로 가도 메뉴 화면이 아님"
    sa.locator(f"a#{group}").click(); sa.wait_for_timeout(1500)
    sa.locator(f"a#{scr}.text_link").click(); sa.wait_for_timeout(4000)
    bad = close_popups(sa)
    if bad:
        return f"모르는 창: {bad}"
    if scr.lower() not in sa.url.lower():
        return f"{title} 화면이 안 열림"
    tops = sa.evaluate("""() => [...document.querySelectorAll('body *')].filter(e => {
        const b = e.getBoundingClientRect(); return b.top >= 0 && b.bottom < 70 && b.width > 0 && e.children.length === 0;
      }).map(e => e.innerText || '')""")
    if not any(card_norm(t) == sa.card_name for t in tops):
        return "위하고 화면 회사명이 카드 회사명과 다름"
    return None


def set_period(sa, m1, m2, y=2026):
    """기간을 y.m1 ~ y.m2 로 맞춘다. 맞으면 None, 아니면 이유.
    달력 아이콘을 누르면 범위 선택창 하나가 뜬다: 왼쪽 판 = 시작, 오른쪽 판 = 끝, 아래 '확인' (2026-12-04 캡처 확인)."""
    bad = close_alerts(sa)   # '조회할 데이터가 존재하지 않습니다' 창이 달력 클릭을 막음
    if bad:
        return f"모르는 창: {bad}"
    icons = sa.locator("span.icon_datefield:visible")
    if icons.count() != 2:
        return f"달력 아이콘 {icons.count()}개"
    icons.nth(0).click(); sa.wait_for_timeout(1000)
    for m, side in ((m1, 0), (m2, -1)):
        mb = sa.locator("button:visible", has_text=re.compile(rf"^{m}월$"))
        if mb.count() != 2:
            return f"달력 {m}월 버튼 {mb.count()}개 (2개여야 함)"
        xs = sorted(range(2), key=lambda i: mb.nth(i).bounding_box()["x"])
        mb.nth(xs[side]).click(); sa.wait_for_timeout(500)
    ok = sa.locator("button.WSC_LUXButton:visible", has_text=re.compile(r"^확인$"))
    if ok.count() != 1:
        return f"달력 확인 버튼 {ok.count()}개"
    ok.click(); sa.wait_for_timeout(1500)
    got =[t.strip() for t in sa.locator("span.fakeinput:visible").all_inner_texts() if re.fullmatch(r"\d{4}\.\d*", t.strip())]
    want = [f"{y}.{m1:02d}", f"{y}.{m2:02d}"]
    return None if got[:2] == want else f"기간이 {got[:2]} (원하는 값 {want})"


class Fail(Exception):
    pass


def button(sa, name):
    return sa.get_by_role("button", name=name, exact=True).locator("visible=true")


def is_closed(sa):
    """버튼이 '마감해제'면 마감된 상태, '마감'이면 아님. 둘 다/둘 다 아니면 Fail."""
    a, b = button(sa, "마감해제").count(), button(sa, "마감").count()
    if (a > 0) == (b > 0):
        raise Fail(f"마감 버튼 상태를 모름 (마감해제 {a}, 마감 {b})")
    return a > 0


def press_confirm(sa, must=None, timeout=10):
    """떠 있는 창의 '확인' 계열 버튼을 누른다. must 가 있으면 창 글자에 그 말이 있어야 누름. 누른 창 첫 줄을 돌려줌."""
    for _ in range(timeout * 2):
        ds = alive_dialogs(sa)
        if ds:
            break
        sa.wait_for_timeout(500)
    else:
        raise Fail(f"기다린 창이 안 뜸 ({must or '확인창'})")
    d = ds[-1]; t = d.inner_text().strip()
    if must and must not in t:
        raise Fail(f"예상과 다른 창: {t.splitlines()[0][:60]}")
    ok = d.locator("button:visible", has_text=re.compile(r"^확인(\(enter\))?$"))
    if ok.count() != 1:
        raise Fail(f"창 확인 버튼 {ok.count()}개: {t.splitlines()[0][:40]}")
    ok.click(); sa.wait_for_timeout(1500)
    return t.splitlines()[0][:60]


def wait_json(sa, part, key, cond, secs=20):
    """sa._got(응답 모음)에서 주소에 part·cond 가 있고 json 에 key 가 있는 마지막 응답."""
    for _ in range(secs * 2):
        for r in reversed(sa._got):
            if part in r.url and cond in r.url:
                try:
                    j = r.json()
                except Exception:
                    continue
                if isinstance(j, dict) and key in j:
                    return j
        sa.wait_for_timeout(500)
    raise Fail(f"조회 응답 안 옴 ({part} {cond})")


# ───────── 근로소득간이지급명세서 하반기 ─────────
def read_geunro(sa):
    """하반기 탭 → GET swhm0101/?singo=2 → (마감여부, 지급월 목록)."""
    if button(sa, "상반기").count():   # 이미 하반기 탭이면 눌러도 조회 안 함 → 상반기 갔다 옴 (2026-12-22 사원불러오기 뒤 멈춤)
        button(sa, "상반기").click(); sa.wait_for_timeout(2000)
    sa._got.clear()
    button(sa, "하반기").click(); sa.wait_for_timeout(2500)
    j = wait_json(sa, "/swhm0101/?", "grp1", "singo=2")
    g1 = (j.get("grp1") or [{}])[0]
    if "하반기" not in str(g1.get("period")):
        raise Fail(f"하반기가 아님: {g1.get('period')}")
    months = sorted({str(r.get("ym_pay")) for r in j.get("grp2") or [] if re.fullmatch(r"\d{2}", str(r.get("ym_pay")))})
    return str(g1.get("yn_close")) == "1", months


def do_geunro(sa, dry, log, shot):
    closed, months = read_geunro(sa)
    if closed != is_closed(sa):
        raise Fail("응답 마감여부와 버튼이 다름")
    has12 = "12" in months
    st = f"{'마감됨' if closed else '마감 전'}, 저장된 지급월 {','.join(months) or '없음'}"
    if dry:
        return f"{st} → {'12월 있음: 마감 예정' if has12 else ('12월 없음: 안 함' if closed or months else '줄 없음: 실제 때 사원불러오기 후 판정')}"
    if closed and not has12:
        return f"{st} → 12월 없음: 안 함 (마감 유지)"
    if closed:
        button(sa, "마감해제").click(); sa.wait_for_timeout(1000)
        log(f"    마감해제 창: {press_confirm(sa)}")
        if is_closed(sa):
            raise Fail("마감해제 뒤에도 마감 상태")
    button(sa, "사원불러오기").click(); sa.wait_for_timeout(1000)
    log(f"    사원불러오기 창: {press_confirm(sa)}")
    closed2, months = read_geunro(sa)
    if "12" not in months:
        return f"{st} → 사원불러오기 뒤 지급월 {','.join(months) or '없음'}: 12월 없음, 마감 안 함" + (" (⚠ 해제된 상태로 남음)" if closed else "")
    sa.screenshot(path=shot("마감전"))
    button(sa, "마감").click(); sa.wait_for_timeout(1000)
    press_confirm(sa, "마감")
    log(f"    완료 창: {press_confirm(sa)}")
    c3, _ = read_geunro(sa)
    sa.screenshot(path=shot("마감후"))
    if not (c3 and is_closed(sa)):
        raise Fail("마감 눌렀는데 마감 상태가 아님")
    return f"{st} → {'다시 ' if closed else ''}마감 완료 (지급월 {','.join(months)})"


# ───────── 사업·기타·이자배당 (기간 조회) ─────────
def query_rows(sa, scr, m1, m2):
    sa._got.clear()   # 사업·이자배당은 기간을 바꾸는 순간 자동 조회 — 그 전에 비워야 응답을 안 놓침
    why = set_period(sa, m1, m2)
    if why:
        raise Fail(why)
    bad = close_alerts(sa)
    if bad:
        raise Fail(f"모르는 창: {bad}")
    button(sa, "조회").first.click(); sa.wait_for_timeout(2000)
    close_alerts(sa)   # '조회할 데이터가 존재하지 않습니다' 는 닫음
    part, key = QUERY[scr]
    # 'from=' 은 from=/dt_from= 둘 다 맞음. '202612' 만 찾으면 앞 조회의 dt_to=202612 를 잘못 집는다 (2026-12-04 실수)
    j = wait_json(sa, part, key, f"from={Y}{m1:02d}&")
    if f"to={Y}{m2:02d}&" not in next(r.url for r in reversed(sa._got) if part in r.url and f"from={Y}{m1:02d}&" in r.url):
        raise Fail("응답 기간이 맞지 않음")
    return [r for r in j.get(key) or [] if isinstance(r, dict)]


def do_period(sa, scr, dry, log, shot):
    """연간(1~12월) 먼저 → 0줄이면 끝(시간 단축). 있으면 12~12 로 12월 판정 → 마감은 다시 1~12월로 조회한 뒤 (사용자 지정)."""
    nyear = len(query_rows(sa, scr, 1, 12))
    closed = is_closed(sa)   # 조회한 뒤에야 버튼이 '마감해제'로 바뀜 (열자마자는 '마감')
    if not nyear:
        return f"{'마감됨' if closed else '마감 전'}, 연간 0줄 → 자료 없음: 안 함"
    n12 = len(query_rows(sa, scr, 12, 12))
    st = f"{'마감됨' if closed else '마감 전'}, 12월 {n12}줄 / 연간 {nyear}줄"
    if not n12:
        return f"{st} → 12월 없음: 안 함"
    if dry:
        return f"{st} → 12월 있음: {'해제 후 다시 ' if closed else ''}마감 예정"
    if len(query_rows(sa, scr, 1, 12)) != nyear:
        raise Fail("1~12월 다시 조회한 줄 수가 달라짐 — 마감 안 함")
    if closed:
        button(sa, "마감해제").click(); sa.wait_for_timeout(1000)
        log(f"    마감해제 창: {press_confirm(sa)}")
        if is_closed(sa):
            raise Fail("마감해제 뒤에도 마감 상태")
        if len(query_rows(sa, scr, 1, 12)) != nyear:
            raise Fail("해제 뒤 연간 줄 수가 달라짐 — 마감 안 함 (⚠ 해제된 상태)")
    sa.screenshot(path=shot("마감전"))
    button(sa, "마감").click(); sa.wait_for_timeout(1000)
    press_confirm(sa, "원천징수 신고")
    log(f"    완료 창: {press_confirm(sa)}")
    sa.wait_for_timeout(1500); sa.screenshot(path=shot("마감후"))
    if not is_closed(sa):
        raise Fail("마감 눌렀는데 버튼이 '마감해제'로 안 바뀜")
    return f"{st} → {'다시 ' if closed else ''}마감 완료"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--sheets", type=int, nargs="*", default=[])
    ap.add_argument("--screens", nargs="*", default=list(SCREENS))
    a = ap.parse_args()
    roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or "")))
              for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
    wb = openpyxl.load_workbook(XLSX, data_only=True, read_only=True)
    outdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "지급명세서마감",
                          f"{'dry_' if a.dry else ''}{datetime.datetime.now():%m%d_%H%M}")
    os.makedirs(outdir, exist_ok=True)
    logf = open(os.path.join(outdir, "결과.txt"), "w", encoding="utf-8")

    def log(s):
        print(s, flush=True); logf.write(s + "\n"); logf.flush()

    log(f"{'[dry — 마감 안 함]' if a.dry else '[실제 마감]'} {datetime.datetime.now():%Y-%m-%d %H:%M}  화면 {a.screens}")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main_pg = mains[0]
        for k, ws in enumerate(wb.worksheets, 1):
            want = norm(ws.cell(3, 3).value)
            if (a.sheets and k not in a.sheets) or not want or ws.title == "양식":
                continue
            log(f"[시트 {k}] {ws.title}")
            biz, _ = biz_of(ws, roster)
            sa = None   # 시간 단축: 회사 탭 하나로 4개 서식을 돈다 ('뒤로' → 다음 서식). 안 되면 탭을 새로 연다
            try:
                for scr in a.screens:
                    name = SCREENS[scr][1]
                    if sa:
                        why = go_screen(sa, scr, back=True)
                        if why:
                            log(f"    (탭 재사용 실패: {why} — 새로 엶)"); sa.close(); sa = None
                    if not sa:
                        main_pg.bring_to_front()
                        sa, why = open_company(c, main_pg, biz, want, scr)
                        if not sa:
                            log(f"  {name}: 안 함 — {why}"); break   # 회사를 못 찾으면 다른 서식도 못 찾음
                        sa._got = []
                        sa.on("response", lambda r, sa=sa: sa._got.append(r) if "/smarta/" in r.url else None)
                    shot = lambda tag, scr=scr: os.path.join(outdir, f"{k:02d}_{scr}_{tag}.png")
                    try:
                        res = do_geunro(sa, a.dry, log, shot) if scr == "SWHM0101" else do_period(sa, scr, a.dry, log, shot)
                        log(f"  {name}: {res}")
                    except Fail as e:
                        log(f"  {name}: 멈춤 — {e}")
                        sa.screenshot(path=shot("멈춤")); sa.close(); sa = None   # 남은 창이 다음 서식을 막지 않게 새로 엶
                    except Exception as e:
                        log(f"  {name}: 멈춤 — 예상 못 한 오류 {str(e).splitlines()[0][:80]}")
                        sa.close(); sa = None
                    time.sleep(2)
            finally:
                if sa:
                    sa.close()
    log(f"끝 — 결과 폴더 {outdir}")


if __name__ == "__main__":
    main()
