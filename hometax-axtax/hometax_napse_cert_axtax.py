"""납부내역증명(납세사실증명) 발급 — 홈택스 세무대리인 신청 → 처리결과 '출력' → PDF(바탕화면).

사용:  python -I hometax_napse_cert_axtax.py --firm 도화기술 --from 202601 --to 202612            (미리보기: 칸만 채움)
       같은 인자 + --apply    (신청·발급·PDF 저장, ★신청 뒤 취소 불가)
       같은 인자 + --print    (신청은 됐는데 출력 전에 멈췄을 때: 처리결과 첫 줄 출력부터)
기본값: 세목 전체 · 사용용도 기타 · 제출처 기타 (사용자 2026-12-24) · 수임여부 '예' · 한글 · 1매.
부품은 hometax_fs_cert_axtax.py 것을 그대로 쓴다. 화면지도 섹션 71.
"""
import argparse, os, re, sys, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # -I 는 스크립트 폴더를 안 넣음
import pdfplumber
from playwright.sync_api import sync_playwright
from axtax_common import CDP, DESKTOP, Fail, Laps, ensure_chrome
from hometax_fs_cert_axtax import P, W, STUB, find_bizno, popup, click_btn, sel_text, save_pdf

MENU = "#menuAtag_0206060000"
RECV = W + "pfm_UTECAAA0Z002_sbx_cvaAplnRecptMthd"


def fill(pg, a, bz):
    pg.locator(MENU).evaluate("e=>e.click()"); time.sleep(8)
    if pg.locator(W + "sbx_cerStrtYr").count() == 0:
        raise Fail("납부내역증명 신청 화면이 안 열림(로그아웃 여부 확인)")
    pg.locator(P + "rad_txaaAplcCl_input_1").evaluate("e=>e.checked||e.click()")   # 세무대리인
    pg.locator(P + "rad_txaaClntCl_input_1").evaluate("e=>e.checked||e.click()")   # 사업자
    time.sleep(1)
    for k, v in [("ibx_txaaClntBsno1", bz[:3]), ("ibx_txaaClntBsno2", bz[3:5]), ("ibx_txaaClntBsno3", bz[5:])]:
        pg.locator(P + k).fill(v)
    pg.locator(P + "btn_txaaClntBsnoChk").click()
    box = popup(pg, "확인")
    if "확인되었" not in box.inner_text():
        raise Fail("사업자번호 확인 실패: " + box.inner_text()[:150])
    if box.locator("input[type=button][value='확인']").count():
        click_btn(box, "확인")
    pg.locator(W + "rad_type_input_0").evaluate("e=>e.checked||e.click()")         # 한글증명
    want = {"sbx_itrfCd": "-전체-", "sbx_cerStrtYr": a.ym1[:4], "sbx_cerStrtMm": a.ym1[4:],
            "sbx_cerEndYr": a.ym2[:4], "sbx_cerEndMm": a.ym2[4:],
            "sbx_fctCerTypeCd": a.usage, "sbx_cvaDcumSbmsOrgnClCd": a.org,
            "pfm_UTECAAA0Z002_sbx_cvaAplnRecptMthd": "인터넷발급(프린터출력)",
            "pfm_UTECAAA0Z002_sbx_cvaAplnRecptIsnHopeQty": "1매"}
    for k, v in want.items():
        pg.locator(W + k).select_option(label=v); time.sleep(0.5)
    time.sleep(1)
    chk = {k.split("sbx_")[-1]: sel_text(pg, W + k) == v for k, v in want.items()}
    chk["사업자번호"] = "".join(pg.locator(P + f"ibx_txaaClntBsno{i}").input_value() for i in (1, 2, 3)) == bz
    print("[입력 확인]", chk)
    if not all(chk.values()):
        raise Fail("입력값이 맞지 않아 멈춤")


def apply_form(pg):
    pg.locator(P + "rad_txaaClntAfaYn_input_0").evaluate("e=>e.click()")
    time.sleep(1)
    if not pg.locator(P + "rad_txaaClntAfaYn_input_0").is_checked():
        raise Fail("수임여부 체크 안 됨")
    agree = pg.locator(W + "chkAgree_input_0")
    if agree.count():
        agree.evaluate("e=>e.checked||e.click()")
    pg.locator(W + "btn_apln").click()
    click_btn(popup(pg, "수임여부를 확인"), "예")          # 이 화면은 작성완료 뒤에 묻는다
    click_btn(popup(pg, "신청하시겠습니까"), "신청하기")
    pg.locator(W + "btn_cvaTrtRsltInqr").wait_for(timeout=30000)     # 접수 창 없이 바로 완료 화면


def print_pdf(ctx, pg, out):
    done = pg.locator(W + "btn_cvaTrtRsltInqr")
    if done.count() and done.is_visible():                          # 신청 완료 화면 → 처리결과
        done.click(); time.sleep(7)
    row = W + "gen_cvaInf_0_"
    if pg.locator(row + "tbx_cvaKndNm").count() == 0:
        raise Fail("민원처리결과 화면이 아님 — 처리결과 조회를 연 뒤 --print")
    kind, stat, when, qty = [pg.locator(row + k).text_content() or "" for k in
                             ("tbx_cvaKndNm", "btn_cvaTrtStatCdNm", "tbx_rcatDtm", "tbx_cerpIsnQty")]
    if not (kind.startswith("납부내역증명") and when.startswith(time.strftime("%Y-%m-%d")) and "처리완료" in stat and qty.startswith("0/")):
        raise Fail(f"처리결과 첫 줄이 이번 신청이 아님/미완료: {kind}·{stat}·{when[:10]}·{qty} — 사람이 확인")
    ctx.add_init_script(STUB)
    for f in pg.frames:
        try: f.evaluate(STUB)
        except Exception: pass
    before = list(ctx.pages)
    pg.locator(row + "btn_cvaDcumGranMthdNm").click()
    click_btn(popup(pg, "발급하시겠습니까"), "예")
    viewer = []
    for _ in range(30):
        viewer = [x for x in ctx.pages if x not in before and "clipreport" in x.url]
        if viewer:
            break
        pg.wait_for_timeout(1000)
    if not viewer:
        raise Fail("증명서 뷰어 탭이 안 열림 — 발급수량을 처리결과 화면에서 확인")
    time.sleep(6)
    n = save_pdf(ctx, viewer[0], out)
    viewer[0].close()
    return n


def check_pdf(out, bz, ym1, ym2):
    """저장본을 다시 열어 증명 종류·사업자번호·수납기간 대조."""
    with pdfplumber.open(out) as d:
        s = re.sub(r"\s", "", "".join(p.extract_text() or "" for p in d.pages))
    dot = lambda y: f"{y[:4]}.{y[4:]}"
    return {"납부내역증명": "납부내역증명" in s, "사업자번호": f"{bz[:3]}-{bz[3:5]}-{bz[5:]}" in s,
            "수납기간": f"{dot(ym1)}~{dot(ym2)}" in s}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", required=True)
    ap.add_argument("--from", dest="ym1", required=True, help="수납기간 시작 YYYYMM")
    ap.add_argument("--to", dest="ym2", required=True, help="수납기간 끝 YYYYMM")
    ap.add_argument("--bizno")
    ap.add_argument("--usage", default="기타")
    ap.add_argument("--org", default="기타", help="제출처")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--print", dest="only_print", action="store_true")
    a = ap.parse_args()
    if not all(re.fullmatch(r"20\d{2}(0[1-9]|1[0-2])", y) for y in (a.ym1, a.ym2)) or a.ym1 > a.ym2:
        raise Fail("--from/--to 는 YYYYMM, 시작 ≤ 끝")
    bz = re.sub(r"\D", "", a.bizno) if a.bizno else find_bizno(a.firm)
    out = os.path.join(DESKTOP, f"{a.firm}_국세납부내역증명_{a.ym1}-{a.ym2}.pdf")
    if (a.apply or a.only_print) and os.path.exists(out):
        raise Fail(f"이미 있음: {out}")
    t = Laps()
    ensure_chrome()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        pages = [x for x in ctx.pages if "hometax.go.kr" in x.url and "sesw" not in x.url]
        if not pages:
            raise Fail("홈택스 탭이 없습니다.")
        pg = pages[0]
        if pg.locator("input[type=password]").filter(visible=True).count() and pg.get_by_text("로그아웃", exact=True).filter(visible=True).count() == 0:
            raise Fail("로그인 화면입니다 — 사람이 로그인해 주세요.")
        if not a.only_print:
            fill(pg, a, bz); t.lap("입력")
            if not a.apply:
                print(f"[미리보기] {a.firm} {a.ym1}~{a.ym2} 칸 채움 — 신청은 안 함"); print(t); return
            apply_form(pg); t.lap("신청")
        n = print_pdf(ctx, pg, out); t.lap("출력·PDF")
        chk = check_pdf(out, bz, a.ym1, a.ym2)
        print(f"[저장] {out} ({n}쪽)\n[재검사] {chk}")
        print(t)
        if not all(chk.values()):
            raise Fail("저장본 재검사에서 다른 곳 있음 — PDF 를 눈으로 확인")


if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        print("[멈춤]", e); sys.exit(1)
