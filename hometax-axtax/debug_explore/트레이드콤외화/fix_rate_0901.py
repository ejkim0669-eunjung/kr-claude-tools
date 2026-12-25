# 2026-12-25 사용자 지시: 양식 JPY 27행(2026.09.01) 환율 8.5942 → 8.5949 (고시값). 한 칸만, 백업 뒤, 앞뒤 전체 칸 비교.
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
b, rb, lb = snap()
assert b[("JPY", "A27")].startswith("2026.09.01") and abs(b[("JPY", "E27")] - 8.5942) < 1e-9, "27행이 예상과 다름"
bk = os.path.join(WORK, "백업", f"외화계좌양식_{time.strftime('%Y%m%d_%H%M%S')}.xls"); shutil.copy2(FORM, bk)
q = FORM.replace("'", "''")
ps = f"""$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application; $x.DisplayAlerts=$false
try{{ $w=$x.Workbooks.Open('{q}'); if($w.ReadOnly){{throw 'readonly - open elsewhere'}}
$w.Worksheets.Item('JPY').Cells.Item(27,5).Value2=8.5949; $w.Save(); $w.Close($true) }}finally{{$x.Quit()}}"""
fd, p = tempfile.mkstemp(suffix=".ps1"); os.close(fd)
try:
    open(p, "w", encoding="utf-8-sig").write(ps)
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", p], capture_output=True, timeout=60)
finally:
    os.remove(p)
if r.returncode: sys.exit("쓰기 실패: " + r.stderr.decode("cp949", "replace")[:300])
a, ra, la = snap()
print("바뀐 칸:", {k: (b.get(k), a.get(k)) for k in set(a) | set(b) if a.get(k) != b.get(k)}, "백업", bk)
for x, y in zip(rb, ra):
    if x["r"] >= 27:
        print(x["r"], x["dt"][:10], "입금차", round(y["inn"] * (y["rate"] - x["rate"])), "출금원화차", round(la[x["r"]]) - round(lb[x["r"]]), "잔액차", round(y["won"] - x["won"], 1))
