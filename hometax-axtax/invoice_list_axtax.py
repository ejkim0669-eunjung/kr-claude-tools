"""
"세무법인 역삼 세금계산서 발행" 명령 — 김은정 담당 기장료 세금계산서 월 작성 (2026-12-09, 12월분 손작업을 코드로)

    python -I invoice_list_axtax.py --month 2027-01 --day 24     # 작성 (발행할 달·발행일)
    python -I invoice_list_axtax.py --month 2027-01 --check      # 이미 만든 달 재검사·대조만 (읽기)
    python -I invoice_list_axtax.py --selftest

하는 일 (폴더 = 바탕화면\\1. 김은정 거래처):
 1. 두 원본을 작업폴더\\백업\\세금계산서발행\\YYYYMMDD 에 백업
 2. 세금계산서 발행분.xlsx — 맨 앞 앞달 시트('26년 11월')를 맨 앞에 복사해 'YY년 M월', A1 제목의 'YYYY년_M월' 만 바꿈 (금액 그대로)
 3. 세금계산서 양식-수정.xls — 맨 앞 '엑셀업로드양식 (k)' 를 맨 앞에 복사해 '(k+1)',
    7행부터 줄마다 작성일자(B)=YYYYMMDD, 일자(W)=DD, 품목(X)='M월 기장료' 만 바꿈 (금액 그대로)
 4. 저장본 재검사: 새 시트가 앞달 시트와 위 칸만 다른지, 세액=10%, 품목금액=합계
 5. 상호 앞 세 글자((주)·㈜·주식회사·괄호·띄어쓰기 뺌)로 발행분↔양식 공급가액 대조 → 백업 폴더 YYYY-MM_발행분_양식_대조.txt
 6. 발행분 그 달 시트만 바탕화면 'YYYY년 M월 세금계산서 발행리스트-김은정.xlsx' 로 저장, 다시 열어 대조
금액이 바뀐 달은 사람이 발행분·양식을 고친 뒤 --check 로 대조한다. 홈택스 업로드·발급은 사람.
엑셀 COM(PowerShell) — .xls 를 쓰려고. 파일이 엑셀에 열려 있으면 멈춘다.
"""
import sys, os, re, json, shutil, argparse, subprocess, tempfile, time
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
FOLDER = os.path.join(DESK, "1. 김은정 거래처")
BOOK = "세금계산서 발행분.xlsx"
FORM = "세금계산서 양식-수정.xls"
BACKUP = os.path.join(HERE, "백업", "세금계산서발행")


def prev_month(y, m):
    return (y - 1, 12) if m == 1 else (y, m - 1)


def book_sheet(y, m):
    return f"{y % 100}년 {m}월"


def key(name):
    # 상호 표기 차이(㈜·(재)·주식회사·띄어쓰기)를 지우고 앞 세 글자 — 사용자 지정 2026-12-09
    return re.sub(r"\(.*?\)|㈜|주식회사|주식히사|\s", "", str(name or ""))[:3]


PS = r"""
$ErrorActionPreference='Stop'
$mode=$env:IL_MODE; $book=$env:IL_BOOK; $form=$env:IL_FORM; $list=$env:IL_LIST
$new=$env:IL_NEW; $src=$env:IL_SRC; $title=$env:IL_TITLE; $date=$env:IL_DATE; $day=$env:IL_DAY; $item=$env:IL_ITEM; $pdate=$env:IL_PDATE
$res=[ordered]@{ok=$false; msg=''; checks=[ordered]@{}; form=@(); book=@()}
function Get-SheetByTrim($w,$n){ $w.Sheets | ? { $_.Name.Trim() -eq $n } | select -First 1 }
function Get-CellDiff($a,$b,$rng){ $va=$a.Range($rng).Formula; $vb=$b.Range($rng).Formula; $d=@()
  for($r=1;$r -le $va.GetLength(0);$r++){ for($c=1;$c -le $va.GetLength(1);$c++){ if("$($va[$r,$c])" -ne "$($vb[$r,$c])"){ $d+=$a.Cells.Item($r,$c).Address($false,$false) } } }; $d }
function Get-FormNew($t){ $t.Sheets | ? { $_.Name -like '엑셀업로드양식*' -and $_.Range('B7').Text -eq $date } | select -First 1 }
$x=New-Object -ComObject Excel.Application; $x.DisplayAlerts=$false
try {
  if($mode -eq 'write'){
    $w=$x.Workbooks.Open($book); if($w.ReadOnly){throw '발행분 파일이 엑셀에 열려 있음 — 닫고 다시 실행'}
    if(Get-SheetByTrim $w $new){ throw "발행분에 '$new' 시트가 이미 있음 (재검사는 --check)" }
    $s0=$w.Sheets.Item(1); if($s0.Name.Trim() -ne $src){ throw "발행분 맨 앞 시트가 앞달 '$src' 가 아님: $($s0.Name)" }
    $t=$x.Workbooks.Open($form); if($t.ReadOnly){throw '양식 파일이 엑셀에 열려 있음 — 닫고 다시 실행'}
    $f0=$t.Sheets.Item(1); if($f0.Name -notmatch '^엑셀업로드양식'){ throw "양식 맨 앞 시트가 엑셀업로드양식이 아님: $($f0.Name)" }
    if(-not $f0.Range('B7').Text.StartsWith($pdate)){ throw "양식 맨 앞 시트 작성일자($($f0.Range('B7').Text))가 앞달이 아님" }
    if(Get-FormNew $t){ throw '양식에 이번 작성일자 시트가 이미 있음' }
    $k=1; $t.Sheets | % { if($_.Name -match '^엑셀업로드양식 \((\d+)\)$' -and [int]$matches[1] -ge $k){ $k=[int]$matches[1]+1 } }
    $s0.Copy($w.Sheets.Item(1)); $s=$w.Sheets.Item(1); $s.Name=$new
    $a1="$($s.Range('A1').Value2)"; if($a1 -notmatch '^\d{4}년_\d+월'){ throw "발행분 A1 제목 모양이 다름" }
    $s.Range('A1').Value2=($a1 -replace '^\d{4}년_\d+월',$title)
    $f0.Copy($t.Sheets.Item(1)); $n=$t.Sheets.Item(1); $n.Name="엑셀업로드양식 ($k)"
    for($r=7;"$($n.Range("A$r").Text)" -ne '';$r++){
      if(-not $n.Range("B$r").Text.StartsWith($pdate)){ throw "양식 B$r 작성일자가 앞달이 아님" }
      $n.Range("B$r").Value2 = $(if($n.Range("B$r").Value2 -is [string]){$date}else{[double]$date})
      $n.Range("W$r").Value2 = $(if($n.Range("W$r").Value2 -is [string]){$day}else{[double]$day})
      $n.Range("X$r").Value2 = ("$($n.Range("X$r").Value2)" -replace '^\d+월',$item) }
    $w.Save(); $t.Save(); $t.Close($false); $w.Close($false)
  }
  # 재검사 — 읽기만
  $w=$x.Workbooks.Open($book,0,$true); $s=Get-SheetByTrim $w $new; $p=Get-SheetByTrim $w $src
  if(-not $s){ throw "발행분에 '$new' 시트가 없음" }
  $bad=@()
  if($p){ $d=@(Get-CellDiff $s $p 'A1:Z120'); if(($d -join ',') -ne 'A1'){ $bad+="발행분 앞달과 다른 칸: $($d -join ',')" } }
  for($r=6;$r -le 120;$r++){ $b="$($s.Range("B$r").Value2)"; if($b -ne '' -and $b.Replace(' ','') -notmatch '계$'){ $res.book+=[pscustomobject]@{row=$r;name=$b;amt=$s.Range("C$r").Value2} } }
  $t=$x.Workbooks.Open($form,0,$true); $n=Get-FormNew $t
  if(-not $n){ throw "양식에 작성일자 $date 시트가 없음" }
  $ni=$n.Index; $pf=$(if($ni -lt $t.Sheets.Count){$t.Sheets.Item($ni+1)}else{$null})
  if($pf -and $pf.Name -like '엑셀업로드양식*' -and $pf.Range('B7').Text.StartsWith($pdate)){
    $cols=@(Get-CellDiff $n $pf 'A1:BG120' | % { $_ -replace '\d','' } | sort -Unique)
    if(($cols -join ',') -notin @('B,W,X','B,W','B,X','B')){ $bad+="양식 앞달과 다른 열: $($cols -join ',')" } }
  for($r=7;"$($n.Range("A$r").Text)" -ne '';$r++){
    $tv=$n.Range("T$r").Value2; $res.form+=[pscustomobject]@{row=$r;name="$($n.Range("M$r").Value2)";amt=$tv}
    if($n.Range("B$r").Text -ne $date -or "$($n.Range("W$r").Text)" -ne $day -or -not $n.Range("X$r").Text.StartsWith($item)){ $bad+="양식 $r행 날짜·품목" }
    if($n.Range("U$r").Value2 -ne [math]::Round($tv*0.1) -or $n.Range("AB$r").Value2 -ne $tv -or $n.Range("AC$r").Value2 -ne $n.Range("U$r").Value2){ $bad+="양식 $r행 금액·세액" } }
  $res.checks['양식시트']=$n.Name; $res.checks['양식줄수']=$res.form.Count; $res.checks['다른칸']=@($bad)
  # 바탕화면 리스트 — 그 달 시트만 새 파일
  if($list){
    if(-not (Test-Path $list)){ $s.Copy(); $nw=$x.ActiveWorkbook; $nw.SaveAs($list,51); $nw.Close($false); $res.checks['리스트']='새로 저장' } else { $res.checks['리스트']='이미 있음(그대로 둠)' }
    $v=$x.Workbooks.Open($list,0,$true); $d=@(Get-CellDiff $v.Sheets.Item(1) $s 'A1:Z120')
    if($v.Sheets.Count -ne 1 -or $d.Count){ $bad+="바탕화면 리스트가 시트와 다름: $($d -join ',')" }; $v.Close($false) }
  $res.checks['다른칸']=@($bad)
  $t.Close($false); $w.Close($false)
  $res.ok = ($bad.Count -eq 0)
} catch { $res.msg=$_.Exception.Message } finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$res | ConvertTo-Json -Depth 5 | Out-File -Encoding utf8 $env:IL_OUT
"""


def run_ps(env):
    with tempfile.TemporaryDirectory() as tmp:
        ps1, out = os.path.join(tmp, "il.ps1"), os.path.join(tmp, "out.json")
        with open(ps1, "w", encoding="utf-8-sig") as f:
            f.write(PS)
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1],
                       env={**os.environ, **env, "IL_OUT": out}, capture_output=True, timeout=600)
        if not os.path.exists(out):
            raise SystemExit("엑셀 작업 결과가 없음 (PowerShell 실행 실패)")
        with open(out, encoding="utf-8-sig") as f:
            return json.load(f)


def match(book, form):
    """세 글자 키로 묶어 공급가액 합 비교. 반환 (줄 목록, 상태별 수)"""
    B, F = defaultdict(list), defaultdict(list)
    for d in book:
        B[key(d["name"])].append(d)
    for d in form:
        F[key(d["name"])].append(d)
    lines, cnt = [], defaultdict(int)
    for k in sorted(set(B) | set(F)):
        bs, fs = B.get(k, []), F.get(k, [])
        ba, fa = sum(d["amt"] or 0 for d in bs), sum(d["amt"] or 0 for d in fs)
        if not fs:
            st = "발행분에만(0원·정상)" if not ba else "양식에없음"
        elif not bs:
            st = "발행분에없음"
        else:
            st = ("같음" if ba == fa else "다름") + ("(여러줄합)" if len(bs) > 1 or len(fs) > 1 else "")
        cnt[st] += 1
        fmt = lambda ds: ", ".join(f"{d['row']}행 {d['name']} {d['amt'] or 0:,.0f}" for d in ds)
        lines.append(f"[{st}] 키={k} | 발행분 {fmt(bs)} (합 {ba:,.0f}) | 양식 {fmt(fs)} (합 {fa:,.0f})")
    return lines, dict(cnt)


def selftest():
    assert key("㈜도화구조") == "도화구" and key("주식회사 우진매니지먼트") == "우진매"
    assert key("(재)한국대학봉사회") == key("(재)한국대학봉사회") == "한국대"
    assert key("이남수 부동산") == key("이남수부동산") and key("베리포커스드(오엘)") == key("베리포커스드")
    assert prev_month(2027, 1) == (2026, 12) and book_sheet(2027, 1) == "27년 1월"
    lines, cnt = match([{"row": 6, "name": "㈜광우", "amt": 0}, {"row": 7, "name": "니스포", "amt": 80000}],
                       [{"row": 7, "name": "니스포", "amt": 80000.0}])
    assert cnt == {"발행분에만(0원·정상)": 1, "같음": 1}, cnt
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM (발행할 달)")
    ap.add_argument("--day", type=int, help="발행일 (일, 예: 24)")
    ap.add_argument("--check", action="store_true", help="이미 만든 달 재검사·대조·바탕화면 리스트만 (발행분·양식은 안 고침)")
    ap.add_argument("--dir", default=FOLDER, help="원본 폴더 (기본 바탕화면\\1. 김은정 거래처)")
    ap.add_argument("--out", default=DESK, help="리스트 저장 폴더 (기본 바탕화면)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.month or not re.fullmatch(r"\d{4}-\d{2}", a.month):
        raise SystemExit("--month YYYY-MM 필요")
    y, m = map(int, a.month.split("-"))
    py, pm = prev_month(y, m)
    book, form = os.path.join(a.dir, BOOK), os.path.join(a.dir, FORM)
    if not a.day:
        raise SystemExit("--day 발행일 필요")
    if not a.check:
        bdir = os.path.join(BACKUP, time.strftime("%Y%m%d_%H%M%S"))
        os.makedirs(bdir)
        for p in (book, form):
            shutil.copy2(p, bdir)
        print("백업:", bdir)
    day = a.day  # --check 도 양식 시트를 작성일자로 찾는다
    env = {"IL_MODE": "check" if a.check else "write", "IL_BOOK": book, "IL_FORM": form,
           "IL_LIST": os.path.join(a.out, f"{y}년 {m}월 세금계산서 발행리스트-김은정.xlsx"),
           "IL_NEW": book_sheet(y, m), "IL_SRC": book_sheet(py, pm), "IL_TITLE": f"{y}년_{m}월",
           "IL_DATE": f"{y}{m:02d}{day:02d}", "IL_DAY": f"{day:02d}", "IL_ITEM": f"{m}월",
           "IL_PDATE": f"{py}{pm:02d}"}
    res = run_ps(env)
    if res.get("msg"):
        raise SystemExit("멈춤: " + res["msg"])
    lines, cnt = match(res["book"], res["form"])
    rpt = os.path.join(BACKUP, f"{a.month}_발행분_양식_대조.txt")
    os.makedirs(BACKUP, exist_ok=True)
    with open(rpt, "w", encoding="utf-8-sig") as f:
        f.write("\n".join(lines) + "\n")
    c = res["checks"]
    print(f"양식 시트: {c['양식시트']} / 줄 수 {c['양식줄수']} / 바탕화면 리스트: {c.get('리스트')}")
    print("재검사:", "통과" if not c["다른칸"] else c["다른칸"])
    print("세 글자 대조:", cnt)
    for l in lines:  # 금액·상호는 파일에만, 화면엔 상태와 행 번호만
        if not l.startswith("[같음") and not l.startswith("[발행분에만"):
            print("  확인필요", l.split("]")[0] + "]", "발행분행", re.findall(r"(\d+)행", l.split("|")[1]),
                  "양식행", re.findall(r"(\d+)행", l.split("|")[2]))
    print("대조 파일:", rpt)
    bad = res["checks"]["다른칸"] or any(k.startswith(("다름", "양식에없음", "발행분에없음")) for k in cnt)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
