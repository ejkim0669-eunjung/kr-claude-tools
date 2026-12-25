# 읽기만: 카과 수정 전 ↔ 후 일반전표 대조 (kagwa_read.py 를 다시 돌린 뒤)
import sys, os, json, collections
sys.stdout.reconfigure(encoding="utf-8")
F = sys.argv[1]; H = os.path.dirname(os.path.abspath(__file__)); won = lambda v: int(float(v or 0))
a = json.load(open(os.path.join(H, f"카과_{F}_수정전.json"), encoding="utf-8")); b = json.load(open(os.path.join(H, f"카과_{F}.json"), encoding="utf-8"))
k = lambda g: (str(g["da_date"]), str(g.get("ty_gubn")), g["cd_acctit"], g.get("cd_trade"), g.get("nm_trade"), g.get("nm_remark"), won(g.get("mn_bungae1")), won(g.get("mn_bungae2")))
A, B = collections.Counter(map(k, a["gen"])), collections.Counter(map(k, b["gen"])); new = B - A
print("일반전표", len(a["gen"]), "→", len(b["gen"]), "| 없어진 줄", sum((A - B).values()), "| 남은 카과", len(b["kagwa"]))
used = collections.Counter()
for x in a["kagwa"]:
    r = x["row"]; s = won(r["mn_sum"]); cost = [l for l in x["lines"] if int(l["ty_gubn"]) == 3 and l["cd_acctit"] != "13500"][0]; cr = [l for l in x["lines"] if int(l["ty_gubn"]) == 4][0]
    d = [q for q in new if q[0] == str(r["da_date"]) and q[1] == "3" and q[6] == s and q[2] == cost["cd_acctit"] and (q[4] or "").strip() == r["nm_trade"].strip()]
    c = [q for q in new if q[0] == str(r["da_date"]) and q[1] == "4" and q[7] == s and q[2] == cr["cd_acctit"] and q[3] == cr["cd_trade"]]
    for q in d + c: used[q] += 1
    print(r["da_date"], r["nm_trade"], "차변", "맞음" if d else "★없음", "대변", "맞음" if c else "★없음")
print("그 밖에 새로 생긴 줄", [q[:6] for q in new if q not in used][:10], "| 새 줄 수", sum(new.values()), "기대", 2 * len(a["kagwa"]))
