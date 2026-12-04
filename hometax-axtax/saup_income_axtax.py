"""사업소득자료입력 엑셀 생성

월별 인건비 파일에서 프리랜서 행을 추출해
SmartA 사업소득자료입력 업로드 양식(.xls)으로 변환한다.

사용법:
  python -I saup_income_axtax.py --source "...\월별 인건비.xlsx" --month 11

필수:
  --source    월별 인건비 .xlsx 파일 경로
  --month     처리할 월 (숫자)

선택:
  --template  사업소득자료입력 양식 .xls (기본: Downloads\\saup_excel (1).xls)
  --income-type  소득구분 텍스트 (기본: 기타인적용역자)
  --tax-rate  세율 % (기본: 3)
"""
import argparse, math, os, re, subprocess, sys, tempfile
import openpyxl

DESKTOP = os.path.join(os.environ["USERPROFILE"], "Desktop")
DEFAULT_TPL = os.path.join(
    os.environ["USERPROFILE"], "Downloads", "saup_excel (1).xls"
)

PS1_BODY = r"""param($tpl, $data, $out)
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
try {
    $lines = @(Get-Content $data -Encoding UTF8 | Where-Object { $_.Trim() -ne "" })
    $wb = $excel.Workbooks.Open($tpl)
    $ws = $wb.Worksheets.Item(1)
    $lastR = 3 + $lines.Count
    $ws.Range("B4:C" + $lastR).NumberFormat = "@"
    $ws.Range("E4:E" + $lastR).NumberFormat = "@"
    $ws.Range("H4:I" + $lastR).NumberFormat = "@"
    $ws.Range("N4:N" + $lastR).NumberFormat = "@"
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $r = 4 + $i
        $f = $lines[$i] -split "`t"
        if ($f.Count -lt 10) { continue }
        $ws.Cells.Item($r, 2)  = $f[0]       # 귀속년월
        $ws.Cells.Item($r, 3)  = $f[1]       # 지급년월일
        $ws.Cells.Item($r, 4)  = $f[2]       # 소득자명
        $ws.Cells.Item($r, 5)  = $f[3]       # 주민등록번호
        $ws.Cells.Item($r, 8)  = $f[4]       # 소득구분
        $ws.Cells.Item($r, 9)  = $f[1]       # 영수일자 = 지급년월일
        $ws.Cells.Item($r, 10) = [int]$f[5]  # 지급총액
        $ws.Cells.Item($r, 11) = [int]$f[6]  # 세율
        $ws.Cells.Item($r, 12) = [int]$f[7]  # 소득세
        $ws.Cells.Item($r, 13) = [int]$f[8]  # 지방소득세
        $ws.Cells.Item($r, 14) = $f[9]        # 내외국인
    }
    if (Test-Path $out) { Remove-Item $out -Force -Confirm:$false }
    $wb.SaveAs($out, 56)
    $wb.Close($false)
    Write-Output "OK $($lines.Count)"
} finally {
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
}
"""


def extract_freelancers(wb, month):
    """월별 시트에서 프리랜서 행 추출 (소계1 위쪽만)"""
    sheet_name = f"{month}월"
    if sheet_name not in wb.sheetnames:
        sys.exit(f"시트 '{sheet_name}'이 없습니다. 있는 시트: {wb.sheetnames}")

    ws = wb[sheet_name]
    rows = []

    for r in range(5, ws.max_row + 1):
        name = ws.cell(r, 5).value
        if name is not None:
            name = str(name).strip()
        if name in ("소계1", "소계2", "총계"):
            break

        pay = ws.cell(r, 9).value
        if not name or pay is None or float(pay) <= 0:
            continue

        jumin = ws.cell(r, 20).value
        if not jumin:
            continue
        jumin = str(jumin).strip()

        full_date = ws.cell(r, 25).value
        if not full_date:
            # col 25 비어있으면 col 3(입금일)에서 가져옴 — "MM.DD" 형태
            col3 = ws.cell(r, 3).value
            if not col3:
                continue
            col3 = str(col3).strip()
            col3_parts = col3.split(".")
            if len(col3_parts) < 2 or not col3_parts[1]:
                continue
            gwisok_yyyy = str(ws.cell(5, 25).value or "").strip().split(".")[0]
            if not gwisok_yyyy:
                gwisok_yyyy = "2026"
            yyyy = gwisok_yyyy
            mm, dd = col3_parts[0].zfill(2), col3_parts[1].zfill(2)
        else:
            full_date = str(full_date).strip()
            parts = full_date.split(".")
            if len(parts) < 3 or not parts[2]:
                continue
            yyyy, mm, dd = parts[0], parts[1].zfill(2), parts[2].zfill(2)
        jumin_clean = re.sub(r"[^0-9]", "", jumin)

        foreign = 0
        if len(jumin_clean) >= 7 and jumin_clean[6] in ("5", "6", "7", "8"):
            foreign = 1

        rows.append(dict(
            gwisok=f"{yyyy}{mm}",
            pay_date=f"{yyyy}{mm}{dd}",
            name=name,
            jumin=jumin_clean,
            total=math.trunc(float(pay)),
            foreign=foreign,
        ))

    return rows


def fill_template_and_save(rows, tpl_path, save_path, income_type, tax_rate):
    """COM으로 양식에 채워 .xls 저장"""
    tmp_dir = os.path.join(tempfile.gettempdir(), "saup_income")
    os.makedirs(tmp_dir, exist_ok=True)

    tsv = os.path.join(tmp_dir, "data.tsv")
    with open(tsv, "w", encoding="utf-8-sig") as f:
        for d in rows:
            tax = math.trunc(d["total"] * tax_rate / 100)
            local_tax = math.trunc(tax * 0.1)
            cols = [
                d["gwisok"], d["pay_date"], d["name"], d["jumin"],
                income_type, str(d["total"]), str(tax_rate),
                str(tax), str(local_tax),
                "1" if d["foreign"] else "0",
            ]
            f.write("\t".join(cols) + "\n")

    ps1 = os.path.join(tmp_dir, "fill.ps1")
    with open(ps1, "w", encoding="utf-8-sig") as f:
        f.write(PS1_BODY)

    result = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
         "-File", ps1, tpl_path, tsv, save_path],
        capture_output=True, text=True, timeout=180,
    )

    for p in (tsv, ps1):
        try:
            os.remove(p)
        except OSError:
            pass

    if "OK" not in result.stdout:
        print(result.stdout, file=sys.stderr)
        print(result.stderr, file=sys.stderr)
        sys.exit("양식 저장 실패")

    return result.stdout.strip()


def main():
    ap = argparse.ArgumentParser(description="사업소득자료입력 엑셀 생성")
    ap.add_argument("--source", required=True, help="월별 인건비 .xlsx 경로")
    ap.add_argument("--month", required=True, type=int, help="처리할 월")
    ap.add_argument("--template", default=DEFAULT_TPL, help="양식 .xls 경로")
    ap.add_argument("--income-type", default="기타인적용역자", help="소득구분")
    ap.add_argument("--tax-rate", type=int, default=3, help="세율 %%")
    args = ap.parse_args()

    if not os.path.exists(args.source):
        sys.exit(f"파일 없음: {args.source}")
    if not os.path.exists(args.template):
        sys.exit(f"양식 없음: {args.template}")

    base = os.path.basename(args.source)
    company = re.sub(r"^[■□▣\s]+", "", base)
    company = re.split(r"[_\-]", company)[0].strip()
    if not company:
        company = "사업소득"

    print(f"원본: {args.source}")
    print(f"월: {args.month}월")

    wb = openpyxl.load_workbook(args.source, data_only=True)
    rows = extract_freelancers(wb, args.month)
    wb.close()

    if not rows:
        sys.exit(f"{args.month}월에 프리랜서 데이터가 없습니다.")

    print(f"추출: {len(rows)}건")
    for d in rows:
        fg = " (외국인)" if d["foreign"] else ""
        print(f"  {d['name']}{fg} | {d['pay_date']} | {d['total']:,}")

    save_path = os.path.join(DESKTOP, f"{company}_사업소득자료입력.xls")
    msg = fill_template_and_save(
        rows, args.template, save_path, args.income_type, args.tax_rate,
    )
    print(f"\n저장: {save_path}")
    print(f"완료: {len(rows)}건 ({args.income_type}, 세율 {args.tax_rate}%) — {msg}")


if __name__ == "__main__":
    main()
