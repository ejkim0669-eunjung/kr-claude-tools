# 원장_214_YYYY.json ↔ 일반전표_YYYY.json 대조(읽기만). 번호 50000 이상 = 매입매출전표. — 2026-12-10
import json, sys, collections
sys.stdout.reconfigure(encoding="utf-8")
y = sys.argv[1]
L = json.load(open(f"원장_214_{y}.json", encoding="utf-8"))
G = json.load(open(f"일반전표_{y}.json", encoding="utf-8"))
M = {(str(r["da_date"]), int(r["no_acct"])): r for r in json.load(open(f"매입매출_{y}.json", encoding="utf-8"))}
amt = lambda r: int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)
gk = collections.Counter((str(r["da_date"]), int(r["no_acct"]), amt(r)) for r in G if str(r.get("cd_acctit")) == "21400")
d = lambda v: f"{len(str(abs(v)))}자리" if v else "0"
out = open(f"원장대조_{y}.txt", "w", encoding="utf-8")
s = collections.Counter(); n = collections.Counter()
for r in L:
    if not r.get("da_date"):
        if "이월" in str(r.get("nm_remark")):
            v = int(float(r.get("mn_bungae_cha") or 0)) - int(float(r.get("mn_bungae_dae") or 0)); s["이월"] += v; n["이월"] += 1
            out.write(f"전기이월 {v}\n")
        continue
    ch = int(float(r.get("mn_bungae_cha") or 0)); da = int(float(r.get("mn_bungae_dae") or 0))
    k = (y + str(r["da_date"]).replace("-", ""), int(r["no_acct"]), ch or da)
    if gk[k] > 0:
        gk[k] -= 1; t = "일반전표"
    elif k[1] >= 50000:
        t = "매입매출"
    else:
        t = "일반전표에없음"
    s[t] += ch - da; n[t] += 1
    m = M.get(k[:2], {})
    out.write(f"{k[0]} {k[1]} {t} 차{ch} 대{da} | {r.get('nm_trade')} | {r.get('nm_remark')} | 품명 {m.get('nm_good')}\n")
for t in s:
    print(y, t, n[t], "줄", "차-대", d(s[t]))
print(y, "일반전표 21400 인데 원장에 없는 줄", sum(gk.values()))
open(f"원장대조_{y}.txt", "a", encoding="utf-8").write(f"합 {dict(s)}\n")
