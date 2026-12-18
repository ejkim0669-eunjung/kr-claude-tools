# -*- coding: utf-8 -*-
"""연말정산 진행 현황 — 위하고 SmartA에서 사원별 간소화 자료 제출 여부 확인.

준비: 9333 크롬(chrome-profile)에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭 1개.
사용:  python -I wehago_yearend_check_axtax.py                 명단 전체
       python -I wehago_yearend_check_axtax.py --rows 1 2      명단 1·2번째 줄만
       python -I wehago_yearend_check_axtax.py --explore        첫 회사에서 간소화입력 화면 탐색만 (캡처)
저장:  바탕 화면\\연말정산 점검\\ 결과.html + 거래처별 캡처(png).
아무것도 저장·변경하지 않는다 — Esc 는 '추가입력' 이라 쓰지 않는다.

메뉴 경로 (2026-11-30 확인):
  SmartA 급여 → menu_1 (근로소득관리/연말정산관리)
  → SWYM0112: 국세청 연말정산 간소화입력 — 사원별 간소화 자료 화면
  → SWYM0102: 연말정산현황 — 급여총액·세액 요약 (간소화 제출 여부 아님)
"""
import sys, os, re, time, argparse, datetime, html
import openpyxl
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
SAVE_BASE = r"C:\Users\admin\Desktop\연말정산 점검"
YEAREND_XLSX = r"C:\Users\admin\Desktop\1. 김은정 거래처\4.연말정산\2026년 귀속 연말정산\2026귀속 연말정산 및 지급명세서.xlsx"
TARGET = {"매월 당월", "반기 당월", "반기 익월"}
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"


def load_zero_employee_firms():
    """연말정산 엑셀에서 연간 인원 합계가 0인 사업장(시트명)을 모은다."""
    skip_sheets = {"양식", "Sheet13"}
    zero = set()
    try:
        wb = openpyxl.load_workbook(YEAREND_XLSX, data_only=True, read_only=True)
    except FileNotFoundError:
        print(f"연말정산 엑셀 없음 — 인원 필터 건너뜀: {YEAREND_XLSX}")
        return zero
    for sn in wb.sheetnames:
        if sn in skip_sheets:
            continue
        ws = wb[sn]
        rows = list(ws.iter_rows(values_only=True))
        total = 0
        for r in rows[4:16]:
            try:
                total += int(r[2] or 0)
            except (ValueError, IndexError):
                pass
        if total == 0:
            zero.add(sn)
    wb.close()
    return zero


def load_targets(rows):
    zero_firms = load_zero_employee_firms()
    if zero_firms:
        print(f"인원 0인 사업장 {len(zero_firms)}곳 제외: {', '.join(sorted(zero_firms))}")
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).active
    out = []
    skipped_zero = 0
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        if str(r[11] or "").strip() not in TARGET or (rows and i not in rows):
            continue
        name = str(r[2] or "").strip()
        if _match_zero(name, zero_firms):
            skipped_zero += 1
            continue
        out.append((i, name, re.sub(r"\D", "", str(r[3] or ""))))
    if skipped_zero:
        print(f"인원 0으로 건너뛴 거래처: {skipped_zero}곳")
    return out


def _match_zero(name, zero_firms):
    """거래처명단 이름이 엑셀 시트명과 맞는지. 완전일치 또는 부분포함."""
    if not zero_firms:
        return False
    for z in zero_firms:
        if z in name or name in z:
            return True
    return False


def is_login(pg):
    return pg.locator("input[type=password]").count() > 0


def close_popups(sa):
    """SmartA 진입 시 뜨는 창들을 안전하게 닫는다."""
    for _ in range(8):
        sa.wait_for_timeout(1500)
        d = sa.locator(DLG)
        if not d.count():
            return None
        top = d.last
        text = top.inner_text()
        if "변경하시겠습니까" in text or "취소하십시오" in text:
            top.get_by_role("button", name="취소", exact=True).click()
        elif "장기요양보험료 산정 방식" in text:
            top.get_by_role("button", name="확인", exact=True).click()
        elif "코드참고사항" in text:
            top.locator("span.WSC_LUXSpriteIcon:visible").first.click()
        else:
            return text.strip().splitlines()[0][:40] if text.strip() else "(글자 없는 창)"
    return "창이 계속 뜸"


def open_gansohwa_screen(sa, outdir):
    """국세청 연말정산 간소화입력(SWYM0112) 화면을 열고 사원 목록을 읽는다.
    반환: (성공여부, 사원목록 또는 오류메시지)
    """
    # 1) 급여 메뉴 → 국세청 연말정산 간소화입력
    sa.locator("a#menu_1").click()
    sa.wait_for_timeout(2000)

    # 중복 ID가 있을 수 있으므로 text_link 클래스 + 텍스트로 찾는다
    link = sa.locator("a.text_link:visible", has_text="국세청 연말정산 간소화입력")
    if link.count() == 0:
        # 다른 메뉴 탭에서도 찾아본다
        for menu_id in ["menu_2", "menu_3", "menu_4", "menu_5", "menu_6"]:
            btn = sa.locator(f"a#{menu_id}")
            if btn.count():
                btn.click()
                sa.wait_for_timeout(2000)
                link = sa.locator("a.text_link:visible", has_text="국세청 연말정산 간소화입력")
                if link.count():
                    break

    if link.count() == 0:
        sa.screenshot(path=os.path.join(outdir, "간소화_메뉴없음.png"))
        return False, "국세청 연말정산 간소화입력 메뉴를 찾지 못함"

    link.first.click()
    sa.wait_for_timeout(6000)
    bad = close_popups(sa)
    if bad:
        sa.screenshot(path=os.path.join(outdir, "간소화_팝업.png"))
        return False, f"모르는 창: {bad}"

    sa.screenshot(path=os.path.join(outdir, "간소화입력_화면.png"))

    # 2) 조회 버튼 클릭 — 사원 목록을 채운다
    query_btn = sa.get_by_role("button", name="조회", exact=True)
    if query_btn.count():
        query_btn.first.click()
        sa.wait_for_timeout(5000)
        bad = close_popups(sa)
        if bad:
            sa.screenshot(path=os.path.join(outdir, "간소화_조회팝업.png"))
            return False, f"조회 후 모르는 창: {bad}"

    # 3) 화면에서 사원 목록 + 간소화 자료 제출 여부 읽기
    return try_read_employee_status(sa, outdir)


def try_read_employee_status(sa, outdir):
    """간소화입력 화면에서 사원별 상태를 읽는다.
    왼쪽 그리드: 사원명 / 주민등록번호 / 암호 / 구분 / 재업로드
    """
    # "데이터가 없습니다" 메시지 확인
    no_data = sa.locator("text=데이터가 없습니다")
    if no_data.count() > 0:
        sa.screenshot(path=os.path.join(outdir, "간소화_데이터없음.png"))
        return True, []

    # 왼쪽 사원 그리드 읽기 (SmartA body_table)
    rows_data = sa.evaluate("""() => {
        // 왼쪽 사원 목록 그리드 — 첫 번째 body_table
        const tables = document.querySelectorAll('table[id*="body_table"]');
        const result = [];
        if (!tables.length) return result;
        const tbl = tables[0];
        const rows = tbl.querySelectorAll('tr');
        for (const row of rows) {
            const cells = [...row.querySelectorAll('td')];
            if (cells.length < 2) continue;
            const texts = cells.map(c => c.innerText.trim());
            // 빈 행 건너뛰기
            if (texts.every(t => !t)) continue;
            result.push(texts);
        }
        return result;
    }""")

    if not rows_data:
        sa.screenshot(path=os.path.join(outdir, "간소화_데이터없음.png"))
        return True, []

    print(f"사원 그리드 {len(rows_data)}행 (열 {len(rows_data[0])}개)")
    if rows_data:
        print(f"첫 행: {rows_data[0][:6]}")

    sa.screenshot(path=os.path.join(outdir, "간소화_사원목록.png"))
    return True, rows_data


def run_one(c, main, idx, name, biz, outdir, explore=False):
    """한 거래처의 연말정산 간소화 자료 현황을 확인한다."""
    if len(biz) != 10:
        return idx, name, "건너뜀", "사업자번호 없음", []
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")

    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz)
    box.press("Enter")
    main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="급여")
    if btn.count() != 1:
        return idx, name, "건너뜀", f"검색 결과 '급여' 버튼 {btn.count()}개", []

    with c.expect_page(timeout=30000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded")
        sa.wait_for_timeout(6000)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
        if promo.count():
            promo.first.click()
            sa.wait_for_timeout(1000)

        firm_outdir = os.path.join(outdir, f"{idx:03d}_{name}")
        os.makedirs(firm_outdir, exist_ok=True)

        if explore:
            ok, data = open_gansohwa_screen(sa, firm_outdir)
            if not ok:
                return idx, name, "탐색실패", data, []
            return idx, name, "탐색완료", f"간소화 업로드 {len(data)}명", data

        ok, data = open_gansohwa_screen(sa, firm_outdir)
        if not ok:
            return idx, name, "확인필요", data, []

        if not data:
            return idx, name, "미제출", "간소화 PDF 업로드 없음", []
        return idx, name, "제출있음", f"간소화 업로드 {len(data)}명", data

    finally:
        sa.close()


def write_html(path, rows, all_employees):
    """결과 HTML 저장."""
    order = {"미제출": 0, "확인필요": 1, "건너뜀": 2, "탐색완료": 3, "탐색실패": 3, "제출있음": 4}
    trs = []
    for idx, name, status, note, emps in sorted(rows, key=lambda r: (order.get(r[2], 9), r[0])):
        trs.append(f"<tr class='{html.escape(status)}'>"
                   f"<td>{idx}</td><td>{html.escape(name)}</td>"
                   f"<td>{html.escape(status)}</td><td>{html.escape(note)}</td></tr>")

    cnt = {}
    for r in rows:
        cnt[r[2]] = cnt.get(r[2], 0) + 1

    emp_section = ""
    if all_employees:
        emp_rows = []
        for firm_name, emp_name, emp_status in all_employees:
            cls = "미제출" if "미" in emp_status or "없" in emp_status else ""
            emp_rows.append(f"<tr class='{cls}'><td>{html.escape(firm_name)}</td>"
                           f"<td>{html.escape(emp_name)}</td><td>{html.escape(emp_status)}</td></tr>")
        emp_section = (f"<h2>사원별 간소화 자료 현황</h2>"
                       f"<table><tr><th>거래처</th><th>사원</th><th>상태</th></tr>"
                       f"{''.join(emp_rows)}</table>")

    with open(path, "w", encoding="utf-8") as f:
        f.write(f"""<!doctype html><meta charset="utf-8"><title>연말정산 간소화 자료 점검</title>
<style>body{{font-family:sans-serif;margin:16px}}td,th{{border:1px solid #ccc;padding:4px 8px}}
table{{border-collapse:collapse;margin-bottom:24px}}
.미제출,.확인필요{{background:#fdd}}.건너뜀{{background:#ffd}}.탐색완료,.탐색실패{{background:#ddf}}.제출있음{{background:#dfd}}</style>
<h2>연말정산 간소화 자료 점검 — 만든 시각 {datetime.datetime.now():%Y-%m-%d %H:%M}</h2>
<p>{' / '.join(f'{k} {v}' for k, v in cnt.items())}</p>
<table><tr><th>명단</th><th>상호</th><th>결과</th><th>비고</th></tr>{''.join(trs)}</table>
{emp_section}""")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--explore", action="store_true", help="첫 회사에서 간소화입력 화면 탐색만")
    a = ap.parse_args()
    targets = load_targets(set(a.rows))
    outdir = os.path.join(SAVE_BASE, datetime.datetime.now().strftime("%Y-%m-%d"))
    os.makedirs(outdir, exist_ok=True)
    print(f"대상 {len(targets)}곳")

    if a.explore:
        targets = targets[:1]
        print("탐색 모드: 첫 회사에서 간소화입력 화면만 확인")

    rows = []
    all_employees = []
    path = os.path.join(outdir, "연말정산점검.html")

    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main_pg = mains[0]
        main_pg.bring_to_front()

        # 시작 전 SmartA 잔여 탭 정리
        for pg in c.pages:
            if "smarta.wehago.com" in pg.url:
                pg.close()

        try:
            for idx, name, biz in targets:
                try:
                    r = run_one(c, main_pg, idx, name, biz, outdir, a.explore)
                except SystemExit:
                    raise
                except Exception as e:
                    r = (idx, name, "확인필요", "오류: " + str(e).splitlines()[0][:80], [])
                rows.append(r)
                print(f"[명단 {r[0]}번] {r[2]} — {r[3]}", flush=True)
                write_html(path, rows, all_employees)
                time.sleep(3)
        finally:
            write_html(path, rows, all_employees)
            print("결과 저장:", path)


if __name__ == "__main__":
    main()
