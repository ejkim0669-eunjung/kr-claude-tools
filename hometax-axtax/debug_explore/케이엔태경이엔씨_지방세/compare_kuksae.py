# 케이엔태경 국세 납부내역증명(2026.01~12 수납, 6건) ↔ 위하고 2026 일반전표(읽기만) — 2026-12-16
import json, sys
sys.stdout.reconfigure(encoding="utf-8")
T = [("2025-12 사업소득세", "0110", 133500, []), ("2025-12 근로소득세", "0110", 169260, []),
     ("2025-07 부가가치세", "0126", 2162520, []), ("2025-06 종합부동산세(본세+농특)", "0303", 11571760, [9643230, 1928530]),
     ("2026-01 사업소득세(반기)", "0710", 690300, []), ("2026-01 근로소득세(반기)", "0710", 246860, [])]
rows = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(float(r.get("mn_bungae1") or 0)) or int(float(r.get("mn_bungae2") or 0))
out = []
for name, day, tot, parts in T:
    S = {tot, *parts, *( [133500+169260] if day=="0110" else []), *([690300+246860] if day=="0710" else [])}
    hits = [r for r in rows if amt(r) in S]
    same = [r for r in rows if str(r["da_date"])[-4:] == day and ("세무서" in f"{r['nm_remark']}{r['nm_trade']}" or r["cd_acctit"] in ("25400","81700","13600","25500","26100"))]
    out.append(f"{name} | 납부 {day} | 금액일치 {len(hits)}줄 | 납부일 세무서·예수금 줄 {len(same)}")
    for r in hits + same:
        out.append(f"     {r['da_date']} {r['no_acct']} {r['ty_gubn']} {r['cd_acctit']} {r['nm_acctit']} {amt(r):,} {r['nm_trade'] or ''} / {r['nm_remark'] or ''}")
open("국세_대조결과.txt", "w", encoding="utf-8").write("\n".join(out))
print("\n".join(out))
