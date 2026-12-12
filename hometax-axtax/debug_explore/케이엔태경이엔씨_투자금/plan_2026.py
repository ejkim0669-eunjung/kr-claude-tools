# 사용승인(2026-02) 기준 대체안 계산(읽기만) — 2026-12-10. 금액 전체는 대체안_2026.txt 에만.
import re, sys
sys.stdout.reconfigure(encoding="utf-8")
LAND = re.compile(r"소유권이전|재평가|감정평가|부동산거래|^녹촌리 254-1$|녹촌리 255 외")
rows = []
for y in (2024, 2025, 2026):
    for l in open(f"원장대조_{y}.txt", encoding="utf-8"):
        if l.startswith(("합", "전기이월")): continue
        h, tr, rm, gd = l.rstrip("\n").split(" | ")
        dt, no, kind, ch, da = h.split()
        rows.append((dt, int(no), kind, int(ch[1:]) - int(da[1:]), tr, rm))
pre = [r for r in rows if r[0] <= "20260228"]; post = [r for r in rows if r[0] > "20260228"]
land = sum(r[3] for r in pre if LAND.search(r[5])); intr = sum(r[3] for r in pre if r[5].startswith("대출"))
bld = sum(r[3] for r in pre) - land
d = lambda v: f"{len(str(abs(v)))}자리"
f = open("대체안_2026.txt", "w", encoding="utf-8")
f.write(f"2/28까지 건설중인자산 {sum(r[3] for r in pre)}\n 토지(취득·취득세·재평가) {land}\n 건물(공사·이자 포함) {bld} (그중 이자 {intr})\n")
print("2/28까지 잔액", d(sum(r[3] for r in pre)), "→ 토지", d(land), "/ 건물", d(bld), "(이자", d(intr), "포함)")
print("3월 뒤 건설중인자산 줄", len(post))
for r in post:
    f.write(f"3월뒤 {r}\n"); print(" ", r[0], r[2], d(r[3]), "|", r[5][:12])
print("토지로 잡은 줄:")
for r in pre:
    if LAND.search(r[5]): f.write(f"토지 {r}\n"); print(" ", r[0], d(r[3]), "|", r[5][:20])
