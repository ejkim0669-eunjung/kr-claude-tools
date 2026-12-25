# -*- coding: utf-8 -*-
"""한국대학봉사회(명단 2번) 빈 줄 계획 보기 + 이미 걸린 코드 중 적요와 어긋나는 줄 찾기 (읽기만, 브라우저 안 씀, 금액은 자릿수만)"""
import sys, os, json, re, collections
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..")))
import wehago_trade_code_axtax as T
D = os.path.join(T.OUT, "전체빈줄")
gl = json.load(open(os.path.join(D, "gl_002.json"), encoding="utf-8"))
pl = json.load(open(os.path.join(D, "plan_002.json"), encoding="utf-8"))
print("gl", len(gl), "마지막", max(r["da_date"] for r in gl))
for o in pl:
    print(o["date"], o["no"], o["acct"], o["gubn"], o["remark"], "|", o["상태"], o.get("근거"), "|", o["code"], o.get("이름"), [c[1] for c in o["후보"]][:4], o.get("결과") or "")
G = [r for r in gl if str(r["cd_acctit"])[:3] in T.ACCTS and not T.blank(r)]
print("코드 걸린 줄", len(G), collections.Counter(str(r["cd_acctit"])[:3] for r in G))
names = collections.defaultdict(set)
for r in G:
    n = re.sub(r"^\d+호(->\d+호)?", "", T.key(r["nm_trade"]))
    if re.fullmatch(r"[가-힣]{2,4}", n): names[n].add(T.code10(r["cd_trade"]))
bad = []
for r in G:
    k, n = T.key(r["nm_remark"]), T.key(r["nm_trade"])
    hit = {x for x in names if len(x) >= 3 and x in k}
    why = "호수다름" if T.room_clash(r["nm_remark"], r["nm_trade"]) else ""
    if hit and not any(x in n for x in hit): why += " 이름다름"
    if why: bad.append((r["da_date"], r["no_acct"], r["cd_acctit"], r["ty_gubn"], r["nm_remark"], "->", r["nm_trade"], why, "장부의그이름코드", {x: len(names[x]) for x in hit}))
print("어긋남", len(bad), collections.Counter(b[7] for b in bad))
for b in bad: print(*b)
