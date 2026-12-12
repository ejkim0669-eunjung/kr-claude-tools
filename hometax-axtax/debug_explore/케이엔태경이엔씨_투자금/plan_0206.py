# 사용승인 2026-02-06 기준 대체전표 안(읽기만) — 2026-12-10. 금액 전체는 대체전표안_20260206.txt 에만.
import re, sys
sys.stdout.reconfigure(encoding="utf-8")
CUT = "20260206"
LAND = re.compile(r"소유권이전|재평가|감정평가|부동산거래|^녹촌리 254-1$|녹촌리 255 외")
rows = []
for y in (2024, 2025, 2026):
    for l in open(f"원장대조_{y}.txt", encoding="utf-8"):
        if l.startswith(("합", "전기이월")): continue
        h, tr, rm, gd = l.rstrip("\n").split(" | ")
        dt, no, kind, ch, da = h.split()
        rows.append((dt, int(no), kind, int(ch[1:]) - int(da[1:]), tr, rm))
assert sum(r[3] for r in rows) == 6670204988, "시산표 잔액과 다름"
pre = [r for r in rows if r[0] <= CUT]; post = [r for r in rows if r[0] > CUT]
yd = [r for r in pre if "양덕원" in r[5]]
land = sum(r[3] for r in pre if LAND.search(r[5]))
ydv = sum(r[3] for r in yd)
bld = sum(r[3] for r in pre) - land - ydv
post_acct = lambda r: "이자비용" if r[5].startswith("대출") else ("전력비" if "전기요금" in r[5] else ("건물" if "공사대금" in r[5] else "?"))
post_sum = {}
for r in post: post_sum[post_acct(r)] = post_sum.get(post_acct(r), 0) + r[3]
assert land + bld + ydv + sum(post_sum.values()) == 6670204988
d = lambda v: f"{len(str(abs(v)))}자리" if v else "0"
f = open("대체전표안_20260206.txt", "w", encoding="utf-8")
f.write(f"[전표1] 2026-02-06 사용승인 대체\n 차 토지 {land}\n 차 건물 {bld}\n 대 건설중인자산 {land + bld}\n")
f.write(f"[보류] 2025-11-01 양덕원리 인건비 (건설중인자산에 남음) {ydv}\n")
f.write("[전표2] 사용승인 뒤 건설중인자산 줄 정리\n" + "".join(f" 차 {k} {v}\n" for k, v in post_sum.items()) + f" 대 건설중인자산 {sum(post_sum.values())}\n")
f.write("사용승인 뒤 줄:\n" + "".join(f"  {r[0]} {r[2]} {r[3]} {post_acct(r)} | {r[4]} | {r[5]}\n" for r in post))
print("전표1 (2026-02-06): 차 토지", d(land), "/ 차 건물", d(bld), "/ 대 건설중인자산", d(land + bld))
print("보류: 양덕원리 인건비", len(yd), "줄", d(ydv))
print("전표2:", {k: d(v) for k, v in post_sum.items()}, "/ 대 건설중인자산", d(sum(post_sum.values())))
for r in post: print("  ", r[0], r[2], d(r[3]), "→", post_acct(r))
print("세 덩어리 합 = 시산표 잔액 OK")
