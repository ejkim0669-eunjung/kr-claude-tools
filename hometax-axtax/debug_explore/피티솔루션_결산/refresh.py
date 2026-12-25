# -*- coding: utf-8 -*-
"""엑셀만: 장부가 바뀐 뒤 피티솔루션 결산자료입력·준비상황 갱신. 자료 = 다시읽기_피티솔루션.json(reread.py) + ../피티솔루션_결산대조/상각_다시읽기.json(dep_read.py). 비교 시트의 숫자 칸은 옛 값(다시읽기_피티솔루션_보험료전.json)과 같은 줄만 새 값으로."""
import sys, os, json, tempfile, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, axtax_common as cm
from openpyxl.styles import Font
H = os.path.dirname(os.path.abspath(__file__)); B = r"C:\Users\admin\Desktop\2026년 귀속 결산\피티,도화구조,도화기술" + "\\"
J = lambda f: json.load(open(os.path.join(H, f), encoding="utf-8")); n = lambda v: int(float(v or 0)); s = lambda v: str(v or "").strip()
f = B + "피티솔루션 12월 귀속 결산자료입력_20261224.xlsx"; wb = openpyxl.load_workbook(f); ws, w = wb["Sheet1"], wb["확인할 것"]
new, old = J("다시읽기_피티솔루션.json")["grid"], J("다시읽기_피티솔루션_보험료전.json")["grid"]; assert [g["nm_item"] for g in new] == [g["nm_item"] for g in old]
ch = {}
for i, (g, o) in enumerate(zip(new, old)):
    assert ws.cell(3 + i, 1).value == g["nm_item"]
    for c, p in ((2, "p0"), (3, "p1"), (4, "p2")):
        if n(g.get(p)) != n(o.get(p)): ch.setdefault(s(g["nm_item"]), []).append((n(o.get(p)), n(g.get(p))))
        ws.cell(3 + i, c).value = g.get(p) or None
print("바뀐 과목", {k: [b - a for a, b in v] for k, v in ch.items()})
v2 = wb["2025 비교"]; mp = {a: b for v in ch.values() for a, b in v}; hit = []
for r in range(3, v2.max_row + 1):
    x = v2.cell(r, 2).value
    if isinstance(x, (int, float)) and int(x) in mp: v2.cell(r, 2).value = mp[int(x)]; hit.append(s(v2.cell(r, 1).value))
print("비교 시트 숫자 칸 갱신", hit)
D = J("../피티솔루션_결산대조/상각_다시읽기.json"); fa = [r for r in D["fa"] if r.get("cd_acctit")]
a = wb["감가상각 안분"]; style = {c: a.cell(3, c).number_format for c in range(1, 11)}; a.delete_rows(3, a.max_row); a["F2"], a["G2"], a["H2"] = "대장 상각비(12월까지)", "장부(12/31 전표)", "차이"
a["A1"] = "고정자산관리대장(12월로 다시 계산된 값, 2026-12-24 읽음) = 2026-12-31 상각 전표. 차량은 차마다, 나머지는 계정별로 한 줄 전표"
gl = collections.Counter()
for g in J("gl_2026.json"):
    if g["da_date"] == 20261231 and s(g["ty_gubn"]) == "3" and s(g["nm_acctit"]) in ("감가상각비", "무형고정자산상각"): gl[s(g["nm_trade"])] += n(g["mn_bungae1"])
r = 3
for k in dict.fromkeys(s(x["nm_acctit"]) for x in fa):
    X = [x for x in fa if s(x["nm_acctit"]) == k]; r0 = r; car = k == "차량운반구"
    for x in X:
        d = s(x["da_acquire"]); a.append([k, s(x["nm_fixast"]), f"{d[:4]}-{d[4:6]}-{d[6:]}", n(x["cnt_conts"]), 12 if d[:4] < "2026" else 13 - int(d[4:6]), n(x["mn_codepre"]), gl.get(s(x["nm_fixast"]), 0) if car else None, None, "공사원가" if k == "기계장치" else "판관비", x["ty_cost"]])
        assert a.cell(r, 4).value == a.cell(r, 5).value, "대장 월수가 12월까지가 아님"; r += 1
    a.append([k + " 소계", None, None, None, None, f"=SUM(F{r0}:F{r-1})", f"=SUM(G{r0}:G{r-1})" if car else gl[k], f"=F{r}-G{r}", None, None])
    for c in range(1, 9): a.cell(r, c).font = Font(bold=True)
    r += 1
for q in range(3, r):
    for c in (6, 7, 8): a.cell(q, c).number_format = "#,##0"
TX = {"감가상각": "고정자산대장이 12월로 다시 계산되어(7월 유압펌프 자산 등록 포함) 12월 31일 전표를 대장 금액에 맞춤 — 대장 = 장부",
      "기계장치 구분": "유압전동펌프(2024-12)와 7월에 산 유압펌프 상각비는 공사원가(618)로 둠 — 2026-12-24 확정. 대장 경비구분은 800번대(판관)로 남아 있음"}
done = set()
for q in range(3, w.max_row + 1):
    if w.cell(q, 1).value in TX: w.cell(q, 2).value = TX[w.cell(q, 1).value]; done.add(w.cell(q, 1).value)
assert done == set(TX)
if not any(w.cell(q, 1).value == "보험료 선급분" for q in range(3, w.max_row + 1)): w.append(["보험료 선급분", "11월 17일 삼성화재 카드 2건은 부가세 공제에서 빼고 일반전표로 옮김. 보험 기간이 2027년까지 이어지면 내년분은 선급비용 — 증권 확인"])
wb.save(f); T = os.path.join(tempfile.mkdtemp(), "c.xlsx"); cm.excel_batch([(f, T, 51)]); z = openpyxl.load_workbook(T, data_only=True); q = z["Sheet1"]
bad = [g["nm_item"] for i, g in enumerate(new) for c, p in ((2, "p0"), (3, "p1"), (4, "p2")) if (q.cell(3 + i, c).value or 0) != (g.get(p) or 0)]
err = [c.coordinate for t in z for row in t.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
y = {s(x[0]): x for x in z["2025 비교"].iter_rows(min_row=3, values_only=True) if x[0]}; tx = next(g["p2"] for g in new if s(g["nm_item"]) == "8. 법인세차감전이익")
dif = [x[7] for x in z["감가상각 안분"].iter_rows(min_row=3, values_only=True) if "소계" in s(x[0])]
assert not bad and not err and y["Ⅷ. 법인세차감전이익"][1] == tx and not any(dif), (bad, err, y["Ⅷ. 법인세차감전이익"][1], tx, dif)
import shutil; shutil.copyfile(T, f); print("재검사 통과 · 이익율", [(x[0], round(x[1] * 100, 2)) for x in q.iter_rows(min_col=6, max_col=7, min_row=3, values_only=True) if isinstance(x[1], float)])
p2 = B + "피티솔루션_세무조정_준비상황_20261224.xlsx"; aw = openpyxl.load_workbook(p2); t = aw["준비상황"]
for q in range(4, t.max_row + 1):
    if t.cell(q, 2).value == "결산 감가상각": t.cell(q, 8).value = "2026-12-31 전표 = 고정자산대장(12월까지) 같음. 상각범위액 시부인."
aw.save(p2)
