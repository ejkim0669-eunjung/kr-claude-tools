"""아이러브안과 수입금액표(의료수입금액 최종 YYYY 시트)에 요양급여비·의료급여비 지급자료를 진료월별로 반영.

입력: ilove_yoyang_axtax.py 로 만든 ok 요양급여비_*.xls, ok 의료급여비_*.xls 의 '지급내역'(원자료) 시트.
규칙(2026-12-04, 기존 1~7월 값으로 확인 — 작성 당시 자료(지급일 ≤ 08-24)로 B·C 7/7, G·H 5/5, D 6/7, E 5/7 일치):
  행 = 진료월(7행=1월 … 18행=12월), 가지급 줄 제외(요양)
  B 본인부담 = 요양 X(심사결정 본인부담금), C 공단부담 = 요양 AQ(지급결정 공단부담금),
  D 환수금 = 요양 AZ(환수금정산금(다)), E 본인부담환급 = 요양 AV(본인부담환급금) 부호 반대(SIGN, 2026-12-19),
  G 본인부담 = 의료 AL(본인부담금), H 공단부담 = 의료 R(지급결정 기금부담금)
빈 칸만 채우고(노란색), 이미 있는 값은 안 바꾸고 자료와 다르면 '확인 필요' 로 알린다(--overwrite 로 바꿈).
I 장애인의료비 = 장애인의료비 파일 P(지급금액)를 O(지급일자)의 지급월 행에 (진료월 없음, 사용자 지정 2026-12-04).
사용: python -I ilove_income_axtax.py 수입금액표.xlsx ok요양.xls ok의료.xls [--jang 장애인의료비.xls] [--year 2026] [--apply] [--overwrite 셀,셀]
  --apply 없으면 미리보기만. 적용 때 원본 백업, 엑셀(COM)로 써서 서식 보존, 저장 뒤 엑셀 재계산 값으로 재검사.
금액은 화면에 찍지 않는다(칸 이름·건수만).
"""
import argparse, json, os, re, shutil, subprocess, sys, tempfile, time
import openpyxl

YO_HDR, YO_NCOL, YO_YM, YO_KIND = 3, 59, 15, 3
ME_HDR, ME_NCOL, ME_YM = 2, 49, 15
GAJI = "가지급"
# 표 열 → (자료, 자료 열 번호 1부터)
RULES = {"B": ("yo", 24), "C": ("yo", 43), "D": ("yo", 52), "E": ("yo", 48),
         "G": ("me", 38), "H": ("me", 18), "I": ("jang", 16)}
JANG_PAY = 15   # 장애인의료비 지급일자(O) — 이 지급월 행에 넣음
# 자료 양수 본인부담환급금 = 공단 지급액에서 빠진 돈(실지급 = 지급결정 − 세액 − 환급금 − …, 17/17줄 확인) → 표에는 부호 반대 (사용자 결정 2026-12-19)
SIGN = {"E": -1}
FIRST_ROW = 7   # 1월


def excel_convert(src, dst, fmt):
    """card_cash_match 에서 복사."""
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{src}',0,$true);$x.CalculateFull();$w.SaveAs('{dst}',{fmt});$w.Close($false)}}finally{{$x.Quit()}}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=180)
    if not os.path.exists(dst):
        sys.exit(f"엑셀 변환 실패: {os.path.basename(src)} {r.stderr.strip()[:200]}")


def num(v):
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str) and re.fullmatch(r"-?\d+", v.strip()):
        return int(v)
    return 0


def raw_rows(path, hdr, ncol, tmp, tag):
    x = os.path.join(tmp, tag + ".xlsx")
    excel_convert(os.path.abspath(path), x, 51)
    ws = openpyxl.load_workbook(x)["지급내역"]
    return [[ws.cell(r, c).value for c in range(1, ncol + 1)]
            for r in range(hdr + 1, ws.max_row + 1) if ws.cell(r, 1).value not in (None, "")]


def ym(v):
    d = re.sub(r"\D", "", str(v))
    return (d[:4], int(d[4:6])) if len(d) >= 6 and d[4:6] != "00" else (None, None)


def compute(yo, me, year, jang=()):
    """{(열, 월): 값}, 그리고 표에 못 들어가는 줄(다른 해 진료분) 수."""
    out, other = {}, {"yo": 0, "me": 0, "jang": 0}
    ymcol = {"yo": YO_YM, "me": ME_YM, "jang": JANG_PAY}
    for src, rows in (("yo", [x for x in yo if x[YO_KIND - 1] != GAJI]), ("me", me), ("jang", jang)):
        for x in rows:
            y, m = ym(x[ymcol[src] - 1])
            if y != str(year):
                other[src] += 1
                continue
            for col, (s, c) in RULES.items():
                if s == src:
                    out[(col, m)] = out.get((col, m), 0) + SIGN.get(col, 1) * num(x[c - 1])
    return out, other


def plan(ws, calc, overwrite):
    write, same, differ = {}, [], []
    for (col, m), v in sorted(calc.items()):
        cell = f"{col}{FIRST_ROW + m - 1}"
        cur = ws[cell].value
        if isinstance(cur, str) and cur.startswith("="):
            differ.append(cell + "(수식칸)")
        elif cur in (None, "") or (isinstance(cur, str) and not cur.strip()):
            if v:
                write[cell] = v
        elif num(cur) == v:
            same.append(cell)
        elif cell in overwrite:
            write[cell] = v
        else:
            differ.append(cell)
    return write, same, differ


def apply(table, sheet, write, tmp):
    stamp = time.strftime("%Y%m%d_%H%M%S")
    backup = table[:-5] + f"_백업_{stamp}.xlsx"
    shutil.copy2(table, backup)
    data = os.path.join(tmp, "write.json")
    json.dump(write, open(data, "w", encoding="utf-8"))
    ps = f'''
$ErrorActionPreference = "Stop"
$v = Get-Content -Raw -Encoding UTF8 '{data}' | ConvertFrom-Json
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false
try {{
  $w = $x.Workbooks.Open('{os.path.abspath(table)}')
  $s = $w.Worksheets.Item('{sheet}')
  foreach ($p in $v.PSObject.Properties) {{ $c = $s.Range($p.Name); $c.Value2 = [double]$p.Value; $c.Interior.Color = 65535 }}
  $x.CalculateFull(); $w.Save(); $w.Close($false)
}} finally {{ $x.Quit() }}
'''
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=180)
    if r.returncode != 0:
        shutil.copy2(backup, table)
        sys.exit(f"쓰기 실패 → 원본 되돌림: {r.stderr.strip()[:300]}")
    return backup


def recheck(table, backup, sheet, write, calc, tmp):
    """저장본을 엑셀로 재계산해 읽고: 쓴 칸 = 자료 계산값, 다른 칸(모든 시트)의 값·수식 = 백업과 같음."""
    x = os.path.join(tmp, "recheck.xlsx")
    excel_convert(os.path.abspath(table), x, 51)
    err = []
    nv, nf = openpyxl.load_workbook(x, data_only=True), openpyxl.load_workbook(x)
    of = openpyxl.load_workbook(backup)
    for cell, v in write.items():
        if num(nv[sheet][cell].value) != v:
            err.append(f"{cell} 값이 자료와 다름")
    for (col, m), v in calc.items():   # 쓴 칸·같았던 칸 모두 자료와 맞는지
        cell = f"{col}{FIRST_ROW + m - 1}"
        if cell in write and num(nv[sheet][cell].value) != v:
            err.append(f"{cell} 재계산 뒤 다름")
    for ws in of.worksheets:
        if ws.title not in nf.sheetnames:
            err.append(f"시트 없어짐: {ws.title}")
            continue
        w2 = nf[ws.title]
        for row in ws.iter_rows():
            for c in row:
                if ws.title == sheet and c.coordinate in write:
                    continue
                a, b = c.value, w2[c.coordinate].value
                fa = lambda v: (v.ref, v.text) if hasattr(v, "text") and hasattr(v, "ref") else v  # 배열수식은 객체라 글자로 비교
                a, b = fa(a), fa(b)
                if a != b and not (a in (None, "") and b in (None, "")) and not (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) < 1e-9):
                    err.append(f"{ws.title}!{c.coordinate} 바뀜")
    return err


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("table")
    ap.add_argument("yoyang")
    ap.add_argument("uiryo")
    ap.add_argument("--jang", help="장애인의료비 지급내역 xls (지급월 행의 I열)")
    ap.add_argument("--year", type=int, default=2026)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--overwrite", default="", help="자료값으로 바꿀 기존 칸, 쉼표로 (예: B11,C11)")
    a = ap.parse_args()
    sheet = f"의료수입금액 최종 {a.year}"
    tmp = tempfile.mkdtemp(prefix="income_")
    yo = raw_rows(a.yoyang, YO_HDR, YO_NCOL, tmp, "yo")
    me = raw_rows(a.uiryo, ME_HDR, ME_NCOL, tmp, "me")
    jang = []
    if a.jang:
        x = os.path.join(tmp, "jang.xlsx")
        excel_convert(os.path.abspath(a.jang), x, 51)
        jw = openpyxl.load_workbook(x).worksheets[0]
        if (jw.cell(1, JANG_PAY).value, jw.cell(1, RULES["I"][1]).value) != ("지급일자", "지급금액"):
            sys.exit("장애인의료비 파일 머리글이 예상(O=지급일자, P=지급금액)과 다름 — 멈춤")
        jang = [[jw.cell(r, c).value for c in range(1, jw.max_column + 1)]
                for r in range(2, jw.max_row + 1) if jw.cell(r, 1).value not in (None, "")]
    calc, other = compute(yo, me, a.year, jang)
    wb = openpyxl.load_workbook(a.table)
    if sheet not in wb.sheetnames:
        sys.exit(f"시트 없음: {sheet}")
    ws = wb[sheet]
    for col in [c for c in RULES if c != "I" or jang]:   # 머리글 확인 — 열이 밀렸으면 멈춤
        h = str(ws[f"{col}5"].value or "").replace("\n", "")
        want = {"B": "본인부담", "C": "공단부담", "D": "환수금", "E": "본인부담환급", "G": "본인부담", "H": "공단부담", "I": "장애인의료비"}[col]
        if h != want:
            sys.exit(f"{col}5 머리글이 '{h}' — 표 모양이 바뀜, 멈춤")
    write, same, differ = plan(ws, calc, {c.strip() for c in a.overwrite.split(",") if c.strip()})
    print(f"요양 {len(yo)}줄(가지급 제외 계산), 의료 {len(me)}줄, 장애인 {len(jang)}줄, {a.year}년 아닌 분 요양 {other['yo']}줄·의료 {other['me']}줄·장애인 {other['jang']}줄은 이 시트 대상 아님")
    print("이미 같음:", same)
    print("새로 채울 칸:", list(write))
    print("기존 값과 자료가 다름(안 바꿈, 확인 필요):", differ)
    if not a.apply:
        print("미리보기만 함 — 반영은 --apply")
        return
    if not write:
        print("채울 칸 없음")
        return
    backup = apply(a.table, sheet, write, tmp)
    err = recheck(a.table, backup, sheet, write, calc, tmp)
    if err:
        shutil.copy2(a.table, a.table[:-5] + "_오류확인필요.xlsx")
        shutil.copy2(backup, a.table)
        sys.exit(f"재검사 틀린 곳 {len(err)}개: {err[:20]} → 원본을 백업으로 되돌리고 결과는 _오류확인필요.xlsx 로 남김")
    print(f"반영 {len(write)}칸(노란색), 저장 후 재검사 통과(쓴 칸=자료, 다른 칸·수식 그대로). 백업: {backup}")


if __name__ == "__main__":
    main()
