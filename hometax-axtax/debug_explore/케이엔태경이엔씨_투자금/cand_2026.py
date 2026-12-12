# 2026 손익 원장에서 현장(녹촌·양덕원 등) 줄 → 건설중인자산 후보 목록(읽기만) — 2026-12-10
import json, re, sys, collections
sys.stdout.reconfigure(encoding="utf-8")
K = re.compile(r"녹촌|양덕원|화도|254-1|255|소유권이전|감정평가|인허가|신축|근린생활|설계|측량|평판재하|옹벽|보강토|한전|전기요금\(10317")
M = {(str(r["da_date"]), int(r["no_acct"])): r for r in json.load(open("매입매출_2026.json", encoding="utf-8"))}
L = json.load(open("원장_손익_2026.json", encoding="utf-8"))
out = open("후보_2026_전체.txt", "w", encoding="utf-8"); c = collections.Counter(); site = collections.Counter()
for code, rows in L.items():
    for r in rows:
        if not r.get("da_date"): continue
        dt = "2026" + str(r["da_date"]).replace("-", ""); no = int(r["no_acct"]); m = M.get((dt, no), {})
        text = f"{r.get('nm_trade')} {r.get('nm_remark')} {m.get('nm_good')} {m.get('nm_memo')}"
        if not K.search(text): continue
        ch = int(float(r.get("mn_bungae_cha") or 0)); da = int(float(r.get("mn_bungae_dae") or 0))
        kind = "매입매출" if no >= 50000 else "일반전표"
        s = "녹촌" if re.search("녹촌|화도|254|255", text) else ("양덕원" if "양덕원" in text else "기타")
        c[(r.get("cd_acctit"), kind)] += 1; site[s] += 1
        out.write(f"{dt} {no} {kind} {r.get('cd_acctit')} 차{ch} 대{da} {s} | {r.get('nm_trade')} | {r.get('nm_remark')} | {m.get('nm_good')}\n")
for k, v in sorted(c.items()): print(k, v)
print("현장별", dict(site))
