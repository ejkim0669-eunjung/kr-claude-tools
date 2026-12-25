# -*- coding: utf-8 -*-
r"""결산자료입력 엑셀(정희농산·경상농산 꼴)에 '작성 이후 매입 추가 시 매출 추가 발행 비율'을 적색으로 표기 (사용자 2026-12-22).
python -I settlement_cost_note_axtax.py "정희농산 12월 귀속 결산자료입력_20261221.xlsx" ["경상농산 …xlsx" …]
python -I settlement_cost_note_axtax.py --selftest
- 찾기: F 칸 글에 '원가율'이 있고 E 칸이 숫자(수식 아님)인 줄 = 기준 원가율 줄(정희 E5 0.9874 '2023년기준원가율', 경상 E5 0.9701 '2025년 원가율').
- 쓰기: 그 줄 +2 행 H~J (비어 있어야 함): H '작성 이후 매입 추가 시 매출 추가 발행' / I =1/E5 (0.00%) / J 설명. 글씨 적색·굵게.
  비율 = 1 ÷ 기준 원가율 — 추가 매입액 × 이 비율만큼 매출을 더 발행해야 원가율이 기준대로 유지된다.
- 엑셀에 열려 있으면 그 통합 문서에 엑셀 COM 으로 쓰고 저장(저장 안 된 변경이 있으면 원본은 두고 '_원가율표기' 사본으로). 닫혀 있으면 엑셀로 열어 쓰고 저장.
- 저장 뒤 openpyxl 로 다시 읽어 세 칸·수식·적색 확인.
"""
import os, sys, re, subprocess, tempfile, argparse
import openpyxl
sys.stdout.reconfigure(encoding="utf-8")


class Stop(Exception):
    pass


def find_row(ws):
    hit = [r for r in range(1, ws.max_row + 1)
           if "원가율" in str(ws.cell(r, 6).value or "") and isinstance(ws.cell(r, 5).value, (int, float))]
    if len(hit) != 1:
        raise Stop(f"기준 원가율 줄(F '원가율' + E 숫자) {len(hit)}개 — 멈춤")
    r = hit[0]
    rate = ws.cell(r, 5).value
    if not 0.5 < rate < 1:
        raise Stop(f"원가율 값이 이상함 {rate}")
    t = r + 2
    busy = [f"{c}{t}" for c in "HIJ" if ws[f"{c}{t}"].value not in (None, "")]
    if busy:
        raise Stop(f"쓸 칸 {busy} 이 비어 있지 않음 — 멈춤")
    return r, t, rate


def write(path, r, t):
    q = lambda v: "'" + str(v).replace("'", "''") + "'"
    full = os.path.abspath(path)
    copy = re.sub(r"(\.xlsx?)$", r"_원가율표기\1", full)
    ps = f"""$ErrorActionPreference='Stop'
$full={q(full)}; $copy={q(copy)}
$own=$false; $w=$null
try {{ $x=[Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application'); foreach($b in $x.Workbooks){{ if($b.FullName -eq $full){{$w=$b}} }} }} catch {{}}
if(-not $w){{ $x=New-Object -ComObject Excel.Application; $x.DisplayAlerts=$false; $own=$true; $w=$x.Workbooks.Open($full) }}
$dirty = -not $w.Saved
$s=$w.Worksheets.Item(1)
$s.Range('H{t}').Value2='작성 이후 매입 추가 시 매출 추가 발행'
$s.Range('I{t}').Formula='=1/E{r}'
$s.Range('I{t}').NumberFormat='0.00%'
$s.Range('J{t}').Value2='추가 매입액 × 이 비율만큼 매출 추가 발행 (=1÷기준원가율 E{r})'
foreach($c in 'H{t}','I{t}','J{t}'){{ $s.Range($c).Font.Color=255; $s.Range($c).Font.Bold=$true }}
if($dirty){{ $w.SaveCopyAs($copy); 'COPY' }} else {{ $w.Save(); 'SAVED' }}
if($own){{ $w.Close($false); $x.Quit() }}
"""
    fd, p1 = tempfile.mkstemp(suffix=".ps1"); os.close(fd)
    try:
        open(p1, "w", encoding="utf-8-sig").write(ps)
        res = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", p1], capture_output=True, text=True, encoding="cp949", errors="replace", timeout=120)
    finally:
        os.remove(p1)
    if res.returncode:
        raise Stop(f"엑셀 쓰기 실패: {res.stderr.strip()[:300]}")
    return copy if "COPY" in res.stdout else full


def check(path, r, t, rate):
    ws = openpyxl.load_workbook(path).worksheets[0]
    i = ws[f"I{t}"]
    ok = (ws[f"H{t}"].value and str(i.value).replace(" ", "") == f"=1/E{r}" and i.number_format == "0.00%"
          and all(str(ws[f"{c}{t}"].font.color.rgb if ws[f"{c}{t}"].font.color else "").endswith("FF0000") for c in "HIJ"))
    return ok, 1 / rate


def selftest():
    wb = openpyxl.Workbook(); ws = wb.active
    ws["E5"], ws["F5"], ws["E6"], ws["F6"] = 0.9874, "2023년기준원가율", "=D6/D3", "현재 원가율"
    assert find_row(ws) == (5, 7, 0.9874)
    ws["H7"] = "x"
    try:
        find_row(ws); raise AssertionError
    except Stop:
        pass
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="*")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    for f in a.files:
        try:
            r, t, rate = find_row(openpyxl.load_workbook(f).worksheets[0])
            out = write(f, r, t)
            ok, v = check(out, r, t, rate)
            print(f"[{os.path.basename(f)}] 원가율 E{r} → H{t}:J{t} 적색 표기, 비율 {v:.2%} — {'저장' if out == os.path.abspath(f) else '사본 저장(원본에 저장 안 된 변경 있음): ' + out}, 재검사 {'같음' if ok else '★다름'}")
        except Stop as e:
            print(f"[{os.path.basename(f)}] 멈춤: {e}")


if __name__ == "__main__":
    main()
