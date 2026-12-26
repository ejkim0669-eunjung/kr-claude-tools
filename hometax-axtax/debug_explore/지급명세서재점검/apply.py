# 승인된 미리보기 엑셀의 '고칠 칸'만 수정.xlsx 에 반영 (엑셀 프로그램으로 써서 서식·인쇄설정 유지). 인자: 미리보기.xlsx [--apply]
import sys, os, json, shutil, subprocess, tempfile, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
import wehago_paystmt_year_check_axtax as W
X = W.XLSX
def load(p): return openpyxl.load_workbook(p, data_only=True), openpyxl.load_workbook(p)
jobs = [(r[0], r[4], r[6], r[7], None if r[8] == "(비움)" else r[8]) for r in openpyxl.load_workbook(sys.argv[1])["고칠 칸"].iter_rows(min_row=2, values_only=True) if r[0]]
v, f = load(X)
assert len({j[:2] for j in jobs}) == len(jobs)
for k, c, cur, fx, new in jobs:
    s = f.worksheets[k - 1]; now = s[c].value
    assert (v.worksheets[k - 1][c].value or None) == (cur or None) and (now == fx if fx else not str(now).startswith("=")), (k, c, "미리보기 뒤 바뀜")
    assert not any(c in m and m.start_cell.coordinate != c for m in s.merged_cells.ranges), (k, c, "합친 칸의 가려진 자리")
    assert new is None or isinstance(new, (int, float)) or new.startswith("="), (k, c, "값 형식")
    assert not s.protection.sheet, (k, "시트 보호")
open(X, "r+b").close()      # 엑셀에서 열려 있으면 여기서 멈춤
print("점검 통과", len(jobs), "칸")
if "--apply" not in sys.argv: sys.exit()
bak = os.path.join(os.path.dirname(X), "백업", os.path.basename(X)[:-5] + time.strftime("_반영전_%Y%m%d_%H%M%S.xlsx"))
shutil.copy2(X, bak); assert open(bak, "rb").read() == open(X, "rb").read(); print("백업", bak)
q = lambda t: "'" + str(t).replace("'", "''") + "'"
L = ["$ErrorActionPreference='Stop'", "$x=New-Object -ComObject Excel.Application", "$x.DisplayAlerts=$false", "try{", f"$w=$x.Workbooks.Open({q(X)},0,$false)", "if($w.ReadOnly){throw 'readonly'}"]
for k, c, _, _, new in jobs:
    r = f"$w.Worksheets.Item({k}).Range('{c}')"
    L.append(f"[void]{r}.ClearContents()" if new is None else f"{r}.Formula={q(new)}" if isinstance(new, str) else f"{r}.Value2=[double]{new}")
    if new is not None: L.append(f"{r}.Font.Color=255")      # 고친 글씨 적색 (사용자 2026-12-25)
L += ["$x.CalculateFull()", "$w.Save()", "$w.Close($false)", "}finally{$x.Quit()}"]
fd, ps = tempfile.mkstemp(suffix=".ps1"); os.close(fd)
open(ps, "w", encoding="utf-8-sig").write("\n".join(L))
r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps], capture_output=True, text=True, encoding="cp949", errors="replace", timeout=180)
os.remove(ps)
if r.returncode: sys.exit("엑셀 쓰기 실패, 원본은 백업 참고: " + r.stderr[:500])
memo = {}
def look(c, skipcolor):      # 서식 '내용' 비교 (openpyxl 서식 객체끼리 != 는 늘 다르다고 나옴)
    key = (id(c.parent.parent), c._style.__repr__() if c.has_style else "", skipcolor)
    if key not in memo:
        ft = c.font
        memo[key] = (c.number_format, ft.name, ft.sz, ft.b, ft.i, ft.u, ft.strike, None if skipcolor else repr(ft.color), repr(c.fill), repr(c.border), repr(c.alignment))
    return memo[key]
# 재검사: 바뀐 칸이 정확히 목록과 같은지, 서식 그대로인지, 오류값 없는지
v2, f2 = load(X); norm = lambda t: t.replace(" ", "") if isinstance(t, str) and t.startswith("=") else t
want = {(k, c): new for k, c, _, _, new in jobs}; diff = set(); style = []; err = []
assert f.sheetnames == f2.sheetnames
for i, (a, b) in enumerate(zip(f.worksheets, f2.worksheets), 1):
    for row in range(1, max(a.max_row, b.max_row) + 1):
        for col in range(1, max(a.max_column, b.max_column) + 1):
            p, n = a.cell(row, col), b.cell(row, col)
            if norm(p.value) != norm(n.value): diff.add((i, n.coordinate))
            if look(p, (i, n.coordinate) in want) != look(n, (i, n.coordinate) in want): style.append((i, n.coordinate))
            e = v2.worksheets[i - 1].cell(row, col).value
            if isinstance(e, str) and e.startswith("#"): err.append((i, n.coordinate))
bad = [x for x, new in want.items() if norm(f2.worksheets[x[0] - 1][x[1]].value) != norm(new)]
print("바뀐 칸", len(diff), "/ 목록에 없는 변경", sorted(diff - set(want)), "/ 안 바뀐 칸", sorted(set(want) - diff), "/ 값 틀림", bad)
notred = [x for x, new in want.items() if new is not None and (f2.worksheets[x[0] - 1][x[1]].font.color is None or f2.worksheets[x[0] - 1][x[1]].font.color.rgb != "FFFF0000")]
print("적색 아님", notred)
print("서식 달라짐(적색 빼고)", len(style), style[:5], "/ 오류값", err[:10])
