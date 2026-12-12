"""
"유니베라신대방" 명령 — 월 매출 세금계산서 발행 자료 작성 (2026-12-09, 11월분 손작업을 코드로)

    python -I univera_sindaebang_axtax.py --month 2026-12 --amount 13000000   # 작성
    python -I univera_sindaebang_axtax.py --month 2026-11 --check             # 이미 쓴 달 재검사만(읽기)
    python -I univera_sindaebang_axtax.py --selftest

하는 일 (폴더 = 바탕화면\\1. 김은정 거래처\\2.개인\\YYYY년\\유니베라 신대방):
 1. 발행내역.xlsx 의 앞 달 시트('26. 10월')를 복사해 맨 앞에 'YY. M월' 시트를 만들고 J15(그 달 공급가액)만 바꾼다.
    사람별 금액(M)은 앞 달 계산식 그대로(비율 × 공급가액, 천원 미만 버림, +1000 줄도 그대로),
    마지막 사람 줄(M13)은 숫자로 '공급가액 − 나머지 합' 을 넣어 합계를 정확히 맞춘다 (앞 달들과 같은 방식).
 2. 원본 세금계산서등록양식(일반).xls 의 줄을 그 달 값으로 바꾼다 — 작성일자(기본 그 달 말일), 일자 칸, 공급가액(T)·세액(U).
    ★새 이름 .xls 로 저장하면 이 PC 엑셀 보안 설정 때문에 '보호를 위해 열지 못함' 으로 막힌다 → 원본에 직접 쓴다.
 3. 저장 뒤 두 파일을 다시 열어 대조(합계=공급가액, 천원 단위, 세액=10%, 양식↔시트 이름·번호·금액·날짜).
백업은 거래처 폴더가 아니라 작업폴더\\백업\\유니베라신대방\\ 에 남긴다 (사용자가 거래처 폴더의 백업을 지움, 2026-12-09).
엑셀 COM(PowerShell)만 쓴다 — .xls 를 읽고 쓰려고. 파일이 엑셀에 열려 있으면 멈춘다.
"""
import sys, os, json, shutil, argparse, calendar, subprocess, tempfile, time

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(os.path.expanduser("~"), "Desktop", "1. 김은정 거래처", "2.개인", "{y}년", "유니베라 신대방")
BOOK = "유니베라 신대방 발행내역.xlsx"
FORM = "세금계산서등록양식(일반).xls"
BIZ = "1180220053"   # 홈택스·위하고 대조(--match) 때 쓰는 사업자번호
BACKUP = os.path.join(HERE, "백업", "유니베라신대방")
PLUG_MAX = 20000     # 마지막 줄 맞춤 금액이 계산값(K)과 이만큼 넘게 다르면 멈춤 (앞 달들은 3,500원 안팎)


def sheet_name(y, m):
    return f"{y % 100}. {m}월"


def prev_month(y, m):
    return (y - 1, 12) if m == 1 else (y, m - 1)


def month_end(y, m):
    return f"{y}{m:02d}{calendar.monthrange(y, m)[1]:02d}"


PS = r"""
$ErrorActionPreference='Stop'
$e=$env:UNI_MODE; $book=$env:UNI_BOOK; $form=$env:UNI_FORM; $new=$env:UNI_NEW; $src=$env:UNI_SRC
$amt=[double]$env:UNI_AMT; $date=$env:UNI_DATE; $day=[int]$env:UNI_DAY; $plugmax=[double]$env:UNI_PLUG
$res=[ordered]@{ok=$false; msg=''; checks=[ordered]@{}}
function Rows($s){ $r=2; while($r -lt 100 -and "$($s.Range("D$r").Text)" -notmatch '합'){ $r++ }; if($r -ge 100){throw '발행내역 시트에 합계 줄이 없음'}; 2..($r-1) }
function FormRows($ws){ $r=7; $o=@(); while(-not [string]::IsNullOrEmpty($ws.Range("A$r").Text)){ $o+=$r; $r++ }; $o }
$x=New-Object -ComObject Excel.Application; $x.DisplayAlerts=$false
try {
  if($e -eq 'write'){
    $w=$x.Workbooks.Open($book); if($w.ReadOnly){throw '발행내역 파일이 엑셀에 열려 있음 — 닫고 다시 실행'}
    if($w.Sheets | ? { $_.Name -eq $new }){ throw "발행내역에 '$new' 시트가 이미 있음 (재검사는 --check)" }
    if(-not ($w.Sheets | ? { $_.Name -eq $src })){ throw "앞 달 시트 '$src' 가 없음" }
    $t=$x.Workbooks.Open($form); if($t.ReadOnly){throw '양식 파일이 엑셀에 열려 있음 — 닫고 다시 실행'}
    $ws=$t.Sheets.Item(1)
    $w.Sheets.Item($src).Copy($w.Sheets.Item(1)); $s=$w.Sheets.Item(1); $s.Name=$new
    $s.Range('J15').Value2=$amt; $x.Calculate()
    $rows=@(Rows $s); $last=$rows[-1]; $sum=0; $rows[0..($rows.Count-2)] | % { $sum+=$s.Range("M$_").Value2 }
    $plug=$amt-$sum; $diff=[math]::Abs($plug-$s.Range("K$last").Value2)
    if($diff -gt $plugmax){ throw "마지막 줄 맞춤 금액이 계산값과 $([math]::Round($diff))원 다름 — 계산식 확인 필요" }
    $s.Range("M$last").Value2=$plug; $x.Calculate()
    $fr=@(FormRows $ws)
    if($fr.Count -ne $rows.Count){ throw "양식 줄 수($($fr.Count))와 발행내역 사람 수($($rows.Count))가 다름" }
    for($i=0;$i -lt $rows.Count;$i++){ if("$($ws.Range("M$($fr[$i])").Value2)" -ne "$($s.Range("D$($rows[$i])").Value2)"){ throw "양식 $($fr[$i])행 이름이 발행내역 순서와 다름" } }
    $useAE = -not [string]::IsNullOrEmpty($ws.Range("AE$($fr[0])").Text)
    for($i=0;$i -lt $rows.Count;$i++){ $r=$fr[$i]; $q=$rows[$i]
      $ws.Range("B$r").Value2=$date; $ws.Range("W$r").Value2=$day; if($useAE){ $ws.Range("AE$r").Value2=$day }
      $ws.Range("T$r").Value2=$s.Range("M$q").Value2; $ws.Range("U$r").Value2=$s.Range("N$q").Value2 }
    $w.Save(); $t.Save(); $t.Close($false); $w.Close($false)
    $res.checks['맞춤차이']=[math]::Round($diff)
  }
  # 재검사 — 저장본을 다시 열어 읽기만
  $w=$x.Workbooks.Open($book,0,$true); $s=$w.Sheets | ? { $_.Name -eq $new }
  if(-not $s){ throw "발행내역에 '$new' 시트가 없음" }
  $t=$x.Workbooks.Open($form,0,$true); $ws=$t.Sheets.Item(1)
  $rows=@(Rows $s); $fr=@(FormRows $ws); $bad=@(); $msum=0; $tsum=0
  $M=$rows | % { $s.Range("M$_").Value2 }
  $M | % { $msum+=$_; if($_ % 1000 -ne 0){ $bad+='천원단위' } }
  if($fr.Count -ne $rows.Count){ $bad+="양식줄수 $($fr.Count)" }
  for($i=0;$i -lt [math]::Min($fr.Count,$rows.Count);$i++){ $r=$fr[$i]; $q=$rows[$i]; $tsum+=$ws.Range("T$r").Value2
    if($s.Range("N$q").Value2 -ne [math]::Round($s.Range("M$q").Value2*0.1)){ $bad+="세액N$q" }
    foreach($p in @(@('T','M'),@('U','N'),@('AB','M'),@('AC','N'),@('M','D'))){ if("$($ws.Range("$($p[0])$r").Value2)" -ne "$($s.Range("$($p[1])$q").Value2)"){ $bad+="$($p[0])$r" } }
    if("$($ws.Range("K$r").Value2)" -ne ("$($s.Range("E$q").Value2)" -replace '-','')){ $bad+="K$r" }
    if($ws.Range("B$r").Text -ne $date){ $bad+="B$r" }; if($ws.Range("W$r").Value2 -ne $day){ $bad+="W$r" } }
  $res.checks['사람수']=$rows.Count; $res.checks['J15=공급가액']=($s.Range('J15').Value2 -eq $amt)
  $res.checks['시트합계=공급가액']=($msum -eq $amt); $res.checks['양식합계=공급가액']=($tsum -eq $amt)
  $res.checks['다른칸']=@($bad); $res.checks['시트위치']=$s.Index
  $t.Close($false); $w.Close($false)
  $res.ok = ($bad.Count -eq 0) -and ($msum -eq $amt) -and ($tsum -eq $amt)
} catch { $res.msg=$_.Exception.Message } finally { $x.Quit() }
$res | ConvertTo-Json -Depth 4 | Out-File -Encoding utf8 $env:UNI_OUT
"""


def run_ps(env):
    with tempfile.TemporaryDirectory() as tmp:
        ps1, out = os.path.join(tmp, "u.ps1"), os.path.join(tmp, "out.json")
        with open(ps1, "w", encoding="utf-8-sig") as f:
            f.write(PS)
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1],
                       env={**os.environ, **env, "UNI_OUT": out}, capture_output=True, timeout=300)
        if not os.path.exists(out):
            raise SystemExit("엑셀 작업 결과가 없음 (PowerShell 실행 실패)")
        with open(out, encoding="utf-8-sig") as f:
            return json.load(f)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM (발행할 달)")
    ap.add_argument("--amount", type=int, help="그 달 공급가액 합계 (원)")
    ap.add_argument("--date", help="작성일자 YYYYMMDD (기본 그 달 말일, 사용자 2026-12-09 11월분에서 정함)")
    ap.add_argument("--check", action="store_true", help="이미 쓴 달 재검사만 (읽기)")
    ap.add_argument("--match", action="store_true", help="먼저 홈택스 카드·현금영수증 ↔ 위하고 대조(이 거래처만) 실행")
    ap.add_argument("--dir", help="폴더 직접 지정 (기본 바탕화면\\1. 김은정 거래처\\2.개인\\YYYY년\\유니베라 신대방)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        assert sheet_name(2026, 11) == "26. 11월" and sheet_name(2027, 1) == "27. 1월"
        assert prev_month(2026, 11) == (2026, 10) and prev_month(2027, 1) == (2026, 12)
        assert month_end(2026, 11) == "20261130" and month_end(2028, 2) == "20280229"
        print("selftest 통과"); return
    if not a.month:
        ap.error("--month 가 필요함")
    y, m = map(int, a.month.split("-"))
    t0 = time.time()
    if a.match:
        subprocess.run([sys.executable, "-I", os.path.join(HERE, "wehago_card_cash_match_axtax.py"), "--only", BIZ])
    folder = a.dir or FOLDER.format(y=y)
    book, form = os.path.join(folder, BOOK), os.path.join(folder, FORM)
    for p in (book, form):
        if not os.path.exists(p):
            raise SystemExit(f"파일 없음: {p}")
    date = a.date or month_end(y, m)
    if len(date) != 8 or not date.startswith(f"{y}{m:02d}"):
        raise SystemExit(f"작성일자 {date} 가 {a.month} 안이 아님")
    py, pm = prev_month(y, m)
    if a.check:
        if a.amount is None:
            raise SystemExit("--check 도 --amount(그 달 공급가액)를 줘야 합계를 대조함")
    elif a.amount is None:
        raise SystemExit("--amount(그 달 공급가액)가 필요함 — 사람에게 먼저 묻기")
    if not a.check:
        bk = os.path.join(BACKUP, time.strftime("%Y%m%d_%H%M%S"))
        os.makedirs(bk, exist_ok=True)
        for p in (book, form):
            shutil.copy2(p, bk)
        print(f"백업: {bk}")
    r = run_ps({"UNI_MODE": "check" if a.check else "write", "UNI_BOOK": book, "UNI_FORM": form,
                "UNI_NEW": sheet_name(y, m), "UNI_SRC": sheet_name(py, pm), "UNI_AMT": str(a.amount),
                "UNI_DATE": date, "UNI_DAY": str(int(date[6:])), "UNI_PLUG": str(PLUG_MAX)})
    if r["msg"]:
        print(f"멈춤: {r['msg']}" + ("" if a.check else " (저장 안 함 — 백업과 원본 같음)"))
    print(f"{'재검사' if a.check else '작성'} {sheet_name(y, m)} 작성일자 {date}")
    for k, v in r["checks"].items():
        print(f"  {k}: {v}")
    print(f"결과: {'통과' if r['ok'] else '확인 필요'} ({time.time() - t0:.0f}초)")
    sys.exit(0 if r["ok"] else 1)


if __name__ == "__main__":
    main()
