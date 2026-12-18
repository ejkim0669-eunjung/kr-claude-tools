# -*- coding: utf-8 -*-
"""위하고 SmartA 회계 — 합계잔액시산표·손익계산서 거래처별 저장.

준비: 9333 크롬(chrome-profile)에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭이 열려 있을 것.
사용:  python -I wehago_report_axtax.py                   명단 전체 (사업자번호 10자리인 곳만)
       python -I wehago_report_axtax.py --rows 6          명단 6번째 줄만
       python -I wehago_report_axtax.py --rows 1 3 6      명단 1·3·6번째 줄만
저장:  바탕 화면\\회계보고서\\{상호}\\합계잔액시산표.png, 손익계산서.png, 합계잔액시산표.pdf, 손익계산서.pdf
순서:  위하고 메인 검색 → '회계' 퀵 버튼 → SmartA 회계 탭 → menu_5(결산재무제표) → SACL0104·SACL0106
조회만 한다. 아무것도 저장·변경하지 않는다. 위하고 Esc 키는 절대 쓰지 않는다.
"""
import sys, os, re, time, argparse, base64
import openpyxl
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
SAVE_BASE = r"C:\Users\admin\Desktop\회계보고서"

REPORTS = [
    ("SACL0104", "합계잔액시산표"),
    ("SACL0106", "손익계산서"),
]


def load_targets(rows):
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if len(biz) != 10 or (rows and i not in rows):
            continue
        out.append((i, str(r[2] or "").strip(), biz))
    return out


def is_login(pg):
    return pg.locator("input[type=password]").count() > 0


def close_promo(sa):
    """SmartA 처음 열릴 때 뜨는 홍보 창을 닫는다."""
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click()
        sa.wait_for_timeout(1000)


def save_pdf(sa, path):
    """CDP Page.printToPDF 로 PDF 저장. canvas 내용은 안 나올 수 있다."""
    try:
        cdp = sa.context.new_cdp_session(sa)
        result = cdp.send("Page.printToPDF", {
            "landscape": True,
            "printBackground": True,
            "scale": 0.65,
            "paperWidth": 11,
            "paperHeight": 8.5,
            "marginTop": 0.3,
            "marginBottom": 0.3,
            "marginLeft": 0.3,
            "marginRight": 0.3,
        })
        pdf_data = base64.b64decode(result["data"])
        with open(path, "wb") as f:
            f.write(pdf_data)
        return True
    except Exception as e:
        print(f"  PDF 실패: {e}")
        return False


def capture_report(sa, menu_id, report_name, outdir, tag, is_first):
    """하나의 보고서 화면을 열고 조회 → 스크린샷 + PDF 저장."""
    if is_first:
        # 첫 보고서: 사이드바 메뉴 클릭
        link = sa.locator(f"a#{menu_id}.text_link:visible")
        if link.count() == 0:
            sa.locator("a#menu_5").click()
            sa.wait_for_timeout(2000)
            link = sa.locator(f"a#{menu_id}.text_link")
        if link.count() == 0:
            link = sa.locator(f"a#{menu_id}")
        if link.count() == 0:
            return f"{report_name} 메뉴 없음"
        link.first.click()
    else:
        # 후속 보고서: URL 해시에서 메뉴 ID 교체
        sa.evaluate(
            f"location.hash = location.hash.replace(/SACL\\d{{4}}/, '{menu_id}')"
        )
    sa.wait_for_timeout(5000)

    # 조회 버튼 클릭
    query_btn = sa.locator("button:visible:has-text('조회')")
    if query_btn.count() == 0:
        return f"{report_name} 조회 버튼 없음"
    query_btn.first.click()
    sa.wait_for_timeout(4000)

    # 스크린샷 (PNG)
    png_path = os.path.join(outdir, f"{report_name}.png")
    sa.screenshot(path=png_path)
    print(f"  {tag} {report_name}.png 저장")

    # PDF
    pdf_path = os.path.join(outdir, f"{report_name}.pdf")
    if save_pdf(sa, pdf_path):
        print(f"  {tag} {report_name}.pdf 저장")

    return None


def run_one(ctx, main, idx, name, biz, outdir):
    tag = f"[{idx}번]"
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")

    # 1) 메인에서 사업자번호 검색
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz)
    box.press("Enter")
    main.wait_for_timeout(3000)

    # 2) '회계' 퀵 버튼
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    if btn.count() != 1:
        return f"{tag} '회계' 버튼 {btn.count()}개 — 건너뜀"

    # 3) SmartA 회계 새 탭
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded")
        sa.wait_for_timeout(6000)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        close_promo(sa)

        # 4) 각 보고서 조회·저장
        for ri, (menu_id, report_name) in enumerate(REPORTS):
            err = capture_report(sa, menu_id, report_name, outdir, tag, ri == 0)
            if err:
                print(f"  {tag} {err}")
            time.sleep(2)

        return None
    finally:
        sa.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    a = ap.parse_args()
    targets = load_targets(set(a.rows))
    print(f"대상 {len(targets)}곳")

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(CDP)
        ctx = browser.contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main_page = mains[0]
        main_page.bring_to_front()

        ok, fail = 0, 0
        for idx, name, biz in targets:
            folder = os.path.join(SAVE_BASE, name)
            os.makedirs(folder, exist_ok=True)
            tag = f"[{idx}번]"
            print(f"{tag} 시작...")
            try:
                err = run_one(ctx, main_page, idx, name, biz, folder)
                if err:
                    print(f"  {err}")
                    fail += 1
                else:
                    print(f"  {tag} 완료")
                    ok += 1
            except SystemExit:
                raise
            except Exception as e:
                print(f"  {tag} 오류: {e}")
                fail += 1
            time.sleep(3)

        print(f"\n완료: 성공 {ok} / 실패 {fail} / 전체 {len(targets)}")


if __name__ == "__main__":
    main()
