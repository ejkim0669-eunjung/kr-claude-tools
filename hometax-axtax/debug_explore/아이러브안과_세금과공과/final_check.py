# 고친 뒤 계정별원장 817·338(2026) ↔ 안분 미리보기 _5 대조(읽기만) — 2026-12-20
import json, os, openpyxl, sys
sys.stdout.reconfigure(encoding="utf-8")
X = os.path.join(os.path.expanduser("~"), "Desktop", "아이러브 안과 추가자료", "아이러브안과_세금과공과_안분_미리보기_20261220_5.xlsx")
v = lambda x: int(float(x.get("mn_bungae_cha") or 0)) - int(float(x.get("mn_bungae_dae") or 0))
L = lambda f: {}.__class__(collections_key(json.load(open(f, encoding="utf-8"))["2026"]))
def collections_key(rows):
    d = {}
    for x in rows:
        if x.get("da_date"): d.setdefault((str(x["da_date_all"])[:8], int(x["no_acct"])), []).append(v(x))
    return d
a8, a3 = L("원장_817.json"), L("원장_338.json")
b8, b3 = L("원장_817_고치기전.json"), L("원장_338_고치기전.json")
bad = 0
for r in openpyxl.load_workbook(X).active.iter_rows(min_row=3, values_only=True):
    if not isinstance(r[1], int): continue
    k = (str(r[0]), r[1]); keep, out = r[6], r[7]
    got8, got3 = sorted(a8.get(k, [])), sorted(a3.get(k, []))
    exp8 = [keep] if keep else []; exp3 = [out] if out else []
    ok = got8 == exp8 and got3 == exp3
    bad += not ok
    if not ok: print("✗", k, r[5], "817", [len(str(x)) for x in got8], "338", [len(str(x)) for x in got3])
# 손대지 않은 전표는 그대로인지(817 건강보험 줄 등)
keys = {(str(r[0]), r[1]) for r in openpyxl.load_workbook(X).active.iter_rows(min_row=3, values_only=True) if isinstance(r[1], int)}
other8 = {k: sorted(x) for k, x in a8.items() if k not in keys}; was8 = {k: sorted(x) for k, x in b8.items() if k not in keys}
other3 = {k: sorted(x) for k, x in a3.items() if k not in keys}; was3 = {k: sorted(x) for k, x in b3.items() if k not in keys}
print("미리보기 21줄 다름", bad, "| 다른 817 줄 같음", other8 == was8, "| 다른 338 줄 같음", other3 == was3)
print("817 합 줄어든 만큼 338 합 늘었나", sum(map(sum, b8.values())) - sum(map(sum, a8.values())) == sum(map(sum, a3.values())) - sum(map(sum, b3.values())))
