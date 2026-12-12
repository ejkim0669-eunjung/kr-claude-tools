"""폴라멜로 인보이스정리 — 인보이스 PDF → 매출자료 업로드 양식(.xls) 년도·월·일·거래처명·공급가액.

  python -I polamello_invoice_axtax.py "인보이스 폴더 또는 PDF들" [--template 양식.xls] [--out 결과.xls]
  python -I polamello_invoice_axtax.py --selftest

- 날짜 = 파일 이름 앞 8자리(입금일, 사용자 확인 2026-12-08). 인보이스 안 날짜와 14일 넘게 다르면 확인목록.
- 거래처 = NAMES(파일 이름 거래처 꼬리표) → 없으면 인보이스 Consignee 'Company Name' → 'Contact Person'.
- 공급가액 = 첫 '<Terms & Conditions>' 바로 위 쪽에서 찾은 합계(Total 줄 → 없으면 금액만 있는 줄). FIX 가 있으면 그 값.
- 매입매출구분 1, 과세유형 16(수출) — 양식 그대로.
- 저장 뒤 다시 열어 쓴 값과 대조(재검사). Wise 캡처 금액은 그림이라 사람(Claude)이 눈으로 대조 — 짝 목록을 출력.
- 확인목록: 같은 PDF 중복(내용 같음), 합계 글자 없음, 공제·크레딧 줄, 새 거래처 꼬리표, Wise 없는 인보이스, 인보이스 없는 Wise.
"""
import argparse, hashlib, os, re, subprocess, sys, tempfile, time
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "서식", "폴라멜로_인보이스_수출_양식.xls")
OUT_DIR = os.path.join(os.path.expanduser("~"), "Desktop", "폴라멜로 자료정리")   # 사용자 지정 2026-12-08
PDFTOTEXT = r"C:\Program Files\Git\mingw64\bin\pdftotext.exe"

# 파일 이름 꼬리표 → 엑셀 거래처명 (2026-12-08 첫 작업 기준)
NAMES = {'PetitAmour': 'Petit Amour', 'hirokke': 'Hiroko Goto(hirokke)', 'Lanoi': 'La noi', 'natalie': 'Natalie LEUNG',
         'WANMOA': 'WANMOA', 'b2select': 'b2select', 'happydou': 'happydou_smallmuseum', 'pawsrus': 'Pawsrus',
         'momozoo': 'MOMOZOO', 'BORO': 'BORO PETCO', 'Clopet': 'Clopet', 'maison': 'MAISON CITY EDIT', 'POMULU': 'POMULU',
         'mii': 'Mii', 'falalapetshop': 'Falalapetshop', 'cheria': 'cheria', 'RihikaChest': 'Rihika Chest', 'KUMI': 'KUMI',
         'Monbijoux': 'Monbijoux'}
# 인보이스 합계 대신 쓸 금액 (파일 이름 → (금액, 까닭)). 사용자가 정한 것만.
FIX = {'20261019-2_Invoice_Lanoi_20261006.pdf': (291200, '10/6 인보이스가 잘못 복사된 파일 → Wise 입금액 (사용자 2026-12-08)')}


def num(s):
    return int(s.replace(",", ""))


def pdf_text(path):
    r = subprocess.run([PDFTOTEXT, "-layout", path, "-"], capture_output=True, timeout=60)
    return r.stdout.decode("utf-8", "replace")


def parse(text):
    """인보이스 글자 → (인보이스 날짜 글자, 거래처, 합계, 메모들)"""
    notes = []
    m = re.search(r"Date\s+([0-9][0-9.\- ]+[0-9])", text)
    inv_date = m.group(1).strip() if m else ""
    names = [n.strip() for n in re.findall(r"Company Name[ \t]+([^\n]*?)(?:\s{2,}|$)", text, re.M)]
    names = [n for n in names if n and n != "Polamello"]
    if not names:
        names = [n.strip() for n in re.findall(r"Contact Person[ \t]+([^\n]*?)(?:\s{2,}|$)", text, re.M) if n.strip()]
    client = names[0] if names else ""
    head = text.split("<Terms")[0]
    lines = [l for l in head.splitlines() if l.strip()]
    total = None
    for i in range(len(lines) - 1, -1, -1):            # 아래에서 위로: Total 줄 또는 금액만 있는 줄
        l = lines[i]
        amts = re.findall(r"\d{1,3}(?:,\d{3})+", l)
        if re.search(r"\bTotal\b", l, re.I):
            if amts:
                total = num(amts[-1])
            elif i + 1 < len(lines) and re.fullmatch(r"\s*[\d,]+\s*", lines[i + 1]):
                total = num(lines[i + 1].strip())        # 합계가 다음 줄로 밀린 모양 (momozoo 8/31)
            break
    if total is None:
        notes.append("Total 글자 없음 → 마지막 금액 줄")
        for l in reversed(lines):
            if re.fullmatch(r"[\s\d,]+", l) and re.search(r"\d{1,3}(?:,\d{3})+", l):
                total = num(re.findall(r"\d{1,3}(?:,\d{3})+", l)[-1]); break
    if re.search(r"Credit|Adjustment|Overpayment|Previous", head, re.I):
        notes.append("공제·크레딧 줄 있음 (합계로 반영)")
    if re.search(r"VAT included", head, re.I):
        notes.append("'VAT included' 글자")
    return inv_date, client, total, notes


def inv_ymd(s):
    p = [int(x) for x in re.findall(r"\d+", s)]
    if len(p) != 3:
        return None
    y = p[0] + 2000 if p[0] < 100 else p[0]
    try:
        return date(y, p[1], p[2])
    except ValueError:
        return None


def collect(paths):
    pdfs, pngs = [], []
    for p in paths:
        if os.path.isdir(p):
            for f in sorted(os.listdir(p)):
                full = os.path.join(p, f)
                (pdfs if f.lower().endswith(".pdf") else pngs if f.lower().endswith(".png") else []).append(full)
        elif p.lower().endswith(".pdf"):
            pdfs.append(p)
    return sorted(pdfs, key=os.path.basename), pngs


def build_rows(pdfs, pngs):
    rows, checks, seen = [], [], {}
    for path in pdfs:
        f = os.path.basename(path)
        m = re.match(r"(\d{8})(?:-\d+)?_(?:Invoice|CIPL)_([^_]+)", f)
        if not m:
            checks.append(f"{f}: 파일 이름 모양이 달라 건너뜀 (YYYYMMDD[-n]_Invoice_거래처_...)"); continue
        d, tag = m.group(1), m.group(2).strip()
        h = hashlib.md5(open(path, "rb").read()).hexdigest()
        if h in seen:
            checks.append(f"{f}: '{seen[h]}' 와 내용이 똑같은 PDF (Wise 입금 따로 있는지 확인)")
        seen[h] = f
        inv_date, client, total, notes = parse(pdf_text(path))
        key = next((k for k in NAMES if tag.lower().startswith(k.lower())), None)
        if key is None:
            notes.append(f"새 거래처 꼬리표 '{tag}' → 인보이스 이름 '{client}' 씀 (NAMES 에 추가할 것)")
        name = NAMES[key] if key else (client or tag)
        if f in FIX:
            total, why = FIX[f]; notes.append(f"FIX 금액 사용: {why}")
        if not total:
            checks.append(f"{f}: 합계를 못 찾음 — 멈춤"); continue
        fd = date(int(d[:4]), int(d[4:6]), int(d[6:]))
        idd = inv_ymd(inv_date)
        if idd is None or abs((fd - idd).days) > 14:
            notes.append(f"인보이스 날짜 '{inv_date}' 가 파일 날짜와 14일 넘게 다름")
        # Wise 짝: 같은 꼬리표 + 파일 날짜 0~7일 뒤 (wise1·wise2 나눠 입금, 이름이 Invoice 인 캡처도 있음), EMS 는 빼기
        wise = []
        for p in pngs:
            b = os.path.basename(p); pm = re.match(r"(\d{8})", b)
            if pm and tag.lower() in b.lower() and "ems" not in b.lower() and 0 <= (date(int(pm[1][:4]), int(pm[1][4:6]), int(pm[1][6:])) - fd).days <= 7:
                wise.append(b)
        if not wise:
            notes.append("같은 날짜 Wise 캡처 없음")
        rows.append(dict(y=fd.year, m=fd.month, d=fd.day, name=name, amt=total, file=f, wise=wise))
        checks += [f"{f}: {n}" for n in notes]
    used = {w for r in rows for w in r["wise"]}
    for p in pngs:
        b = os.path.basename(p)
        if b not in used and not b.startswith("._"):
            checks.append(f"{b}: 인보이스 짝이 없는 캡처 — EMS(배송비)·이름 없는 캡처는 Claude 가 열어 보고 매출 빠짐인지 확인")
    return rows, checks


PS_WRITE = r"""
$ErrorActionPreference='Stop'
$rows = Get-Content -LiteralPath '{tsv}' -Encoding UTF8
$x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
try {{
  $w = $x.Workbooks.Open('{tpl}', 0, $true); $s = $w.Worksheets.Item(1)
  $r = 2
  foreach($line in $rows) {{ $p = $line -split "`t"
    $s.Cells.Item($r,1).Value2=[int]$p[0]; $s.Cells.Item($r,2).Value2=[int]$p[1]; $s.Cells.Item($r,3).Value2=[int]$p[2]
    $s.Cells.Item($r,4).Value2=1; $s.Cells.Item($r,5).Value2=16; $s.Cells.Item($r,10).Value2=$p[3]; $s.Cells.Item($r,12).Value2=[double]$p[4]; $r++ }}
  $w.SaveAs('{out}', 56); $w.Close($false)
  $w = $x.Workbooks.Open('{out}', 0, $true); $s = $w.Worksheets.Item(1); $o = @()
  for($r=2; $r -le $rows.Count+2; $r++) {{ $o += ((1,2,3,4,5,10,12 | % {{ "$($s.Cells.Item($r,$_).Value2)" }}) -join "`t") }}
  $w.Close($false); Set-Content -LiteralPath '{back}' -Value $o -Encoding UTF8
}} finally {{ $x.Quit() }}
"""


def write_xls(rows, tpl, out):
    tmp = tempfile.mkdtemp()
    tsv, back, ps1 = (os.path.join(tmp, n) for n in ("rows.tsv", "back.tsv", "w.ps1"))
    open(tsv, "w", encoding="utf-8").write("\n".join(f"{r['y']}\t{r['m']}\t{r['d']}\t{r['name']}\t{r['amt']}" for r in rows))
    open(ps1, "w", encoding="utf-8-sig").write(PS_WRITE.format(tsv=tsv, tpl=tpl, out=out, back=back))  # BOM 없으면 한글 경로 깨짐
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1], capture_output=True, text=True, timeout=300)
    if not os.path.exists(back):
        sys.exit(f"엑셀 쓰기 실패: {r.stderr.strip()[:300]}")
    got = [l.split("\t") for l in open(back, encoding="utf-8-sig").read().splitlines()]
    bad = []
    for i, row in enumerate(rows):   # 재검사: 저장본 값 = 인보이스에서 뽑은 값
        exp = [str(row['y']), str(row['m']), str(row['d']), "1", "16", row['name'], str(row['amt'])]
        if got[i] != exp:
            bad.append(f"{i + 2}행 기대 {exp} 저장 {got[i]}")
    if got[len(rows)][0]:
        bad.append(f"{len(rows) + 2}행에 남은 값 (양식에 옛 자료?)")
    return bad


def selftest():
    a = "Date 2026. 7. 2.\nCompany Name Polamello      Company Name Petit Amour\nno Item\n1 Top S 1 21,000 21,000\n Total 22   386,400\n<Terms & Conditions>\n Total 9 1\n"
    assert parse(a)[1:3] == ("Petit Amour", 386400), parse(a)
    b = "Date 2026-10-24\nCompany Name Polamello  Company Name Falalapetshop\nPhone 010-8727-3717  Phone 010-2288-4199\n5 Shipping Cost   3,000\n    0   4     120,600\n<Terms"
    p = parse(b); assert p[2] == 120600 and any("Total" in n for n in p[3]), p
    c = "Date 2026-08-31\nCompany Name Polamello\n Company Name MOMOZOO\n7 Credit Adjustment\n Total   6\n      113,400\n<Terms"
    p = parse(c); assert p[1:3] == ("MOMOZOO", 113400) and any("크레딧" in n for n in p[3]), p
    assert inv_ymd("26. 11. 20.") == date(2026, 11, 20)
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="*")
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--out")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.paths:
        sys.exit("인보이스 폴더나 PDF 를 주세요")
    t0 = time.time()
    pdfs, pngs = collect(a.paths)
    rows, checks = build_rows(pdfs, pngs)
    if any("멈춤" in c for c in checks):
        print("\n".join(checks)); sys.exit("합계를 못 찾은 인보이스가 있어 멈춤")
    out = a.out or os.path.join(OUT_DIR, "폴라멜로 인보이스 수출_작성.xls")
    if os.path.exists(out):
        out = out[:-4] + time.strftime("_%H%M") + ".xls"
    bad = write_xls(rows, os.path.abspath(a.template), os.path.abspath(out))
    report = os.path.splitext(out)[0] + "_확인목록.txt"
    with open(report, "w", encoding="utf-8-sig") as fh:
        fh.write(f"인보이스 {len(pdfs)}장 → {len(rows)}줄, 재검사 불일치 {len(bad)}\n\n[재검사]\n" + "\n".join(bad or ["모두 같음"]))
        fh.write("\n\n[확인목록]\n" + "\n".join(checks or ["없음"]))
        fh.write("\n\n[Wise 대조용 짝] 행 | 파일 | 엑셀 금액 | Wise 캡처\n")
        fh.write("\n".join(f"{i + 2} | {r['file']} | {r['amt']} | {', '.join(r['wise']) or '-'}" for i, r in enumerate(rows)))
    print(f"인보이스 {len(pdfs)}장 → {len(rows)}줄 / 재검사 불일치 {len(bad)} / 확인목록 {len(checks)}건 / {time.time() - t0:.0f}초")
    print("결과:", out); print("목록:", report)
    for c in checks:
        print(" -", c)


if __name__ == "__main__":
    main()
