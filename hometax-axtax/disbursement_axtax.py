"""역삼세무회계 지출품의서 자동 생성

사용법:
  python -I disbursement_axtax.py ^
    --payroll   "C:\...\급여대장.xls" ^
    --incentive "C:\...\인센티브.xls" ^
    --insurance 3681090 ^
    --month 11 ^
    --pay-date 2026-12-04 ^
    [--settlement "강민정 중도퇴직 정산" 979420 "소득세환급 등 -1,128,740 / 보험추가납부 149,320 / 차인지급 979,420"]

필수:
  --payroll     급여대장 .xls 파일 경로
  --incentive   인센티브 .xls 파일 경로 (없으면 생략 가능)
  --insurance   사회보험 납부할 총액 (건보+장기요양+연금+고용+산재)
  --month       귀속월 (숫자, 예: 11)
  --pay-date    지급일/품의일 (YYYY-MM-DD)

선택:
  --settlement  추가 정산 시트: "제목" 금액 "세부사항" (3개 인자)
  --workbook    품의서 양식 파일 경로 (기본: 역삼세무회계 품의서 양식 (급여등).xlsx)
"""
import argparse, datetime, os, subprocess, sys, tempfile
import openpyxl


DEFAULT_WORKBOOK = (
    r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인"
    r"\2026년 법인자료\세무법인 역삼\원천"
    r"\역삼세무회계 품의서 양식 (급여등).xlsx"
)


# ── 한글 금액 ────────────────────────────────────────
def num_to_korean(n):
    units = ['', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구']
    pos = ['', '십', '백', '천']
    big = ['', '만', '억']
    result = ''
    s = str(abs(n))
    length = len(s)
    for i, ch in enumerate(s):
        digit = int(ch)
        remaining = length - i - 1
        big_idx = remaining // 4
        pos_idx = remaining % 4
        if digit == 0:
            continue
        result += units[digit] + pos[pos_idx]
        if pos_idx == 0 and big_idx > 0:
            result += big[big_idx]
    return result


def amount_display(n):
    """일금...원정(\\금액) 형식"""
    return f"일금{num_to_korean(n)}원정(\u005c{n:,})"


# ── .xls → .xlsx 변환 (Excel COM) ───────────────────
def xls_to_xlsx(src):
    tmp = os.path.join(tempfile.gettempdir(), "claude_xls")
    os.makedirs(tmp, exist_ok=True)
    dst = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + ".xlsx")
    ps = (
        f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
        f"try{{$w=$x.Workbooks.Open('{src}',0,$true);"
        f"$w.SaveAs('{dst}',51);$w.Close($false)}}"
        f"finally{{$x.Quit()}}"
    )
    subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps],
        capture_output=True, text=True, timeout=120,
    )
    if not os.path.exists(dst):
        sys.exit(f"변환 실패: {src}")
    return dst


def read_net_pay(xls_path):
    """급여대장/인센티브 .xls에서 차인지급액(합계행 O열 마지막 값)을 읽는다."""
    xlsx = xls_to_xlsx(xls_path)
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    ws = wb.active
    # 마지막 데이터행에서 차인지급액 찾기: O열(15) 아래쪽부터 탐색
    net_pay = None
    for r in range(ws.max_row, 0, -1):
        v = ws.cell(r, 15).value  # O열
        if v is not None and isinstance(v, (int, float)) and v != 0:
            net_pay = int(v)
            break
    if net_pay is None:
        sys.exit(f"차인지급액을 찾을 수 없음: {xls_path}")
    return net_pay


# ── 시트 생성 ────────────────────────────────────────
def find_template(wb, keyword):
    """가장 최근(시트목록 앞쪽) 사회보험/급여 템플릿 시트를 찾는다."""
    for name in wb.sheetnames:
        if keyword in name:
            return name
    return None


def make_sheet(wb, template_name, title, items, pay_date, detail=None):
    """
    items: [(적요, 금액), ...]
    총액은 items 금액의 합.
    """
    src = wb[template_name]
    ws = wb.copy_worksheet(src)
    ws.title = title

    total = sum(amt for _, amt in items)
    ws['G6'] = items[0][0] if len(items) == 1 else items[0][0].rsplit(' ', 1)[0]
    # G6에는 품의제목 — 첫 항목 적요와 같거나 간략히
    ws['G6'] = items[0][0]
    ws['G8'] = pay_date
    ws['V8'] = pay_date
    ws['B34'] = pay_date
    ws['G11'] = amount_display(total)

    for i, (desc, amt) in enumerate(items):
        row = 14 + i
        if i > 0:
            ws[f'B{row}'] = i + 1
        ws[f'E{row}'] = desc
        ws[f'M{row}'] = amt
        ws[f'S{row}'] = '계좌이체'
        ws[f'Y{row}'] = pay_date

    if detail:
        ws['B28'] = detail

    ws.print_area = '$B$2:$AD$36'
    return ws


# ── main ─────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="역삼세무회계 지출품의서 생성")
    parser.add_argument("--payroll", required=True, help="급여대장 .xls 경로")
    parser.add_argument("--incentive", default=None, help="인센티브 .xls 경로")
    parser.add_argument("--insurance", type=int, required=True, help="사회보험 납부 총액")
    parser.add_argument("--month", type=int, required=True, help="귀속월 (숫자)")
    parser.add_argument("--pay-date", required=True, help="지급일 YYYY-MM-DD")
    parser.add_argument("--settlement", nargs=3, metavar=("제목", "금액", "세부사항"),
                        action="append", default=[], help="추가 정산: 제목 금액 세부사항")
    parser.add_argument("--workbook", default=DEFAULT_WORKBOOK, help="품의서 양식 파일 경로")
    args = parser.parse_args()

    pay_date = datetime.datetime.strptime(args.pay_date, "%Y-%m-%d")
    month_str = f"{args.month}월"
    date_prefix = pay_date.strftime("%Y%m%d")

    print(f"귀속월: {month_str}, 지급일: {args.pay_date}")

    # 급여·인센티브 차인지급액 읽기
    payroll_net = read_net_pay(args.payroll)
    print(f"급여 차인지급액: {payroll_net:,}")

    incentive_net = 0
    if args.incentive and os.path.exists(args.incentive):
        incentive_net = read_net_pay(args.incentive)
        print(f"인센티브 차인지급액: {incentive_net:,}")

    print(f"사회보험 총액: {args.insurance:,}")

    # 품의서 파일 열기
    wb = openpyxl.load_workbook(args.workbook)

    # 템플릿 찾기 (가장 최근 시트)
    ins_tmpl = find_template(wb, '사회보험')
    pay_tmpl = find_template(wb, '급여')
    if not ins_tmpl or not pay_tmpl:
        sys.exit("템플릿 시트를 찾을 수 없습니다")
    print(f"템플릿: {ins_tmpl}, {pay_tmpl}")

    new_sheets = []

    # 1) 사회보험
    title1 = f"{date_prefix} 사회보험"
    make_sheet(wb, ins_tmpl, title1,
               [(f"{month_str} 사회보험", args.insurance)], pay_date)
    new_sheets.append(title1)

    # 2) 급여
    title2 = f"{date_prefix}급여"
    pay_items = [(f"{month_str} 직원급여", payroll_net)]
    if incentive_net:
        pay_items.append((f"{month_str} 인센티브", incentive_net))
    make_sheet(wb, pay_tmpl, title2, pay_items, pay_date)
    new_sheets.append(title2)

    # 3) 추가 정산
    for sett in args.settlement:
        s_title, s_amount, s_detail = sett
        s_amount = int(s_amount)
        title3 = f"{date_prefix} {s_title}"
        make_sheet(wb, ins_tmpl, title3,
                   [(s_title, s_amount)], pay_date, detail=s_detail)
        new_sheets.append(title3)

    # 새 시트를 맨 앞으로
    for sname in reversed(new_sheets):
        idx = wb.sheetnames.index(sname)
        wb.move_sheet(sname, offset=-idx)

    wb.save(args.workbook)
    print(f"\n저장 완료: {args.workbook}")
    print(f"추가된 시트: {new_sheets}")


if __name__ == "__main__":
    main()
