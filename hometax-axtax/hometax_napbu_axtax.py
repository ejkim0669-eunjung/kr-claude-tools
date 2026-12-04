"""
홈택스 납부서 저장 (세목 자동 구분)

신고내역 조회(접수증·납부서) 화면에서 납부서를 PDF로 저장한다.
사용자가 화면을 열고 조회 결과가 나와 있는 상태에서 실행한다.

세목(원천세·부가가치세·종합소득세·법인세 등)은 신고서종류 열에서 자동 판별하고,
바탕화면에 세목별 폴더를 만들어 저장한다.

사용 예:
    python -I hometax_napbu_axtax.py                 # 화면의 전체 건
    python -I hometax_napbu_axtax.py --month 11       # 11월분만
    python -I hometax_napbu_axtax.py --month 10 11    # 10·11월분

이 파일은 조회만 한다. 로그인은 절대 다루지 않는다.
"""

import argparse
import base64
import os
import time
from pathlib import Path

from playwright.sync_api import TimeoutError as PlaywrightTimeout
from playwright.sync_api import sync_playwright

CDP_URL = "http://127.0.0.1:9333"
TABLE_ID = "mf_txppWframe_UTERNAAZ0Z31_wframe_ttirnam101DVOListDes_body_table"
POPUP_ID = "mf_txppWframe_UTERNAAZ0Z31_wframe_UTERNAAB40"

TAX_TYPE_MAP = {
    "원천징수": "원천세",
    "부가가치세": "부가가치세",
    "종합소득세": "종합소득세",
    "법인세": "법인세",
}


def detect_tax_type(filing_type):
    """신고서종류 텍스트에서 세목명을 판별한다."""
    for keyword, tax_name in TAX_TYPE_MAP.items():
        if keyword in filing_type:
            return tax_name
    return filing_type.rstrip("신고서").rstrip("확정").strip() or "기타"


def find_hometax_page(ctx):
    for pg in ctx.pages:
        if "hometax" in pg.url:
            return pg
    return None


def read_rows(page):
    """테이블에서 과세연월·신고서종류·상호·사업자번호를 읽는다. 보이는 행만."""
    grid_id = TABLE_ID.replace("_body_table", "")
    row_count = page.evaluate(
        """(id) => { try { return $w.getComponentById(id).getRowCount(); } catch(e) { return -1; } }""",
        grid_id,
    )
    return page.evaluate("""([tableId, maxRows]) => {
        const table = document.getElementById(tableId);
        if (!table) return [];
        const rows = table.querySelectorAll('tbody tr');
        const limit = maxRows > 0 ? maxRows : rows.length;
        const result = [];
        for (let i = 0; i < Math.min(rows.length, limit); i++) {
            const tds = rows[i].querySelectorAll('td');
            if (tds.length < 14) continue;
            const period = (tds[2]?.textContent || '').trim();
            const filingType = (tds[3]?.textContent || '').trim();
            const name = (tds[6]?.textContent || '').trim();
            const bizno = (tds[7]?.textContent || '').trim();
            if (!period || !name) continue;
            result.push({ index: i, period, filingType, name, bizno });
        }
        return result;
    }""", [TABLE_ID, row_count])


def close_popup(page):
    """납부서 목록 팝업 닫기."""
    page.evaluate("""(popupId) => {
        const popup = document.getElementById(popupId);
        if (popup) {
            const closeBtn = popup.querySelector('[id$="_close"]');
            if (closeBtn) closeBtn.click();
        }
    }""", POPUP_ID)
    time.sleep(1)


def save_napbu_pdf(page, ctx, row_index, out_dir, label):
    """row_index 행의 납부서를 PDF로 저장한다."""

    btn = page.locator(
        f"#{TABLE_ID} tbody tr:nth-child({row_index + 1}) td:nth-child(14) button"
    )
    if btn.count() == 0:
        print(f"  [!] 행 {row_index}: 납부서 보기 버튼 없음")
        return False
    btn.click()
    time.sleep(3)

    output_btn = page.locator(f"#{POPUP_ID} button:text('출력')")
    try:
        output_btn.wait_for(state="visible", timeout=8000)
    except PlaywrightTimeout:
        print(f"  [!] 행 {row_index}: 출력 버튼이 나타나지 않음")
        close_popup(page)
        return False

    try:
        with ctx.expect_page(timeout=15000) as new_page_info:
            output_btn.click()
        report_page = new_page_info.value
    except PlaywrightTimeout:
        print(f"  [!] 행 {row_index}: 납부서 페이지가 열리지 않음")
        close_popup(page)
        return False

    time.sleep(2)
    try:
        report_page.wait_for_load_state("networkidle", timeout=15000)
    except PlaywrightTimeout:
        pass

    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / f"{label}.pdf"
    cdp = report_page.context.new_cdp_session(report_page)
    try:
        result = cdp.send("Page.printToPDF", {
            "printBackground": True,
            "paperWidth": 8.27,
            "paperHeight": 11.69,
            "marginTop": 0.3,
            "marginBottom": 0.3,
            "marginLeft": 0.3,
            "marginRight": 0.3,
        })
        pdf_data = base64.b64decode(result["data"])
        pdf_path.write_bytes(pdf_data)
        print(f"  저장: {pdf_path.name} ({len(pdf_data):,} bytes)")
    finally:
        cdp.detach()

    report_page.close()
    time.sleep(1)
    close_popup(page)
    return True


def main():
    parser = argparse.ArgumentParser(description="홈택스 납부서 PDF 저장 (세목 자동 구분)")
    parser.add_argument("--month", type=int, nargs="+",
                        help="귀속월 필터 (생략하면 화면 전체)")
    args = parser.parse_args()

    desktop = Path(os.path.expanduser("~/Desktop"))

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(CDP_URL)
        ctx = browser.contexts[0]
        page = find_hometax_page(ctx)
        if not page:
            print("홈택스 페이지를 찾지 못했습니다")
            return

        close_popup(page)

        rows = read_rows(page)
        if not rows:
            print("신고내역 테이블에서 데이터를 읽지 못했습니다")
            return

        if args.month:
            target_months = [f"{m}월" for m in args.month]
            targets = [r for r in rows
                       if any(m in r["period"] for m in target_months)]
        else:
            targets = rows

        if not targets:
            print("대상 건이 없습니다")
            return

        print(f"총 {len(rows)}건 중 대상 {len(targets)}건")
        ok = 0
        for r in targets:
            tax_type = detect_tax_type(r["filingType"])
            out_dir = desktop / f"{tax_type} 납부서"
            safe_name = r["name"].replace("/", "_").replace("\\", "_")
            label = f"{safe_name}_{tax_type}납부서_{r['period']}"
            print(f"\n[{tax_type}] [{r['period']}] {safe_name}")
            if save_napbu_pdf(page, ctx, r["index"], out_dir, label):
                ok += 1
            time.sleep(2)

        print(f"\n완료: {ok}/{len(targets)}건")
        browser.close()


if __name__ == "__main__":
    main()
