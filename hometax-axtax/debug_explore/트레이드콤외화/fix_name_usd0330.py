# 2026-12-25 사용자 지시: 양식 USD 2026.03.30 출금 34,000 줄 내용 '수수료외화징수' → '유한회사 트레이드콤' (은행 원본 기재내용). 한 칸만, 백업 뒤, 앞뒤 전체 칸 비교.
import sys, os, shutil, time, subprocess, tempfile
sys.path.insert(0, r"C:\hometax-axtax"); sys.dont_write_bytecode = True
import openpyxl
from tradecom_fx_jpy_axtax import FORM, WORK, to_xlsx
from tradecom_fx_krw_axtax import read_form, CUR
def snap():
    p = to_xlsx(FORM)
    f = openpyxl.load_workbook(p); v = openpyxl.load_workbook(p, data_only=True)
    cells = {(w.title, c.coordinate): c.value for w in f for r in w.iter_rows(max_row=600) for c in r if c.value is not None}
    return cells, read_form(v["JPY"], CUR["JPY"][1]), {r: v["JPY"].cell(r, 12).value for r in range(4, 41)}
b, _, _ = snap()
R = [c[1:] for (s, c), v in b.items() if s == "USD" and c[0] == "B" and str(v).strip() == "수수료외화징수"]
assert len(R) == 1 and str(b[("USD", "A" + R[0])]).startswith("2026.03.30") and b[("USD", "E" + R[0])] == 34000, R
bk = os.path.join(WORK, "백업", f"외화계좌양식_{time.strftime('%Y%m%d_%H%M%S')}.xls"); shutil.copy2(FORM, bk)
q = FORM.replace("'", "''")
ps = f"""$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application; $x.DisplayAlerts=$false
try{{ $w=$x.Workbooks.Open('{q}'); if($w.ReadOnly){{throw 'readonly - open elsewhere'}}
$w.Worksheets.Item('USD').Cells.Item({R[0]},2).Value2='유한회사 트레이드콤'; $w.Save(); $w.Close($true) }}finally{{$x.Quit()}}"""
fd, p = tempfile.mkstemp(suffix=".ps1"); os.close(fd)
try:
    open(p, "w", encoding="utf-8-sig").write(ps)
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", p], capture_output=True, timeout=60)
finally:
    os.remove(p)
if r.returncode: sys.exit("쓰기 실패: " + r.stderr.decode("cp949", "replace")[:300])
a, _, _ = snap()
print("바뀐 칸:", {k: (b.get(k), a.get(k)) for k in set(a) | set(b) if a.get(k) != b.get(k)}, "백업", bk)
