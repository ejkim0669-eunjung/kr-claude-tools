import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_notice_axtax as wn
from wehago_autoslip_send_axtax import norm
EX = ("한국대학봉사회", "큐플러스", "플레이모도")
t = wn.load_targets(set())
keep = [x for x in t if not any(e in x[1] for e in EX)]
print("전체", len(t), "제외", len(t)-len(keep), "대상", len(keep), "사업자번호없음", sum(len(x[2])!=10 for x in keep))
print("제외 명단번호", [x[0] for x in t if x not in keep])
