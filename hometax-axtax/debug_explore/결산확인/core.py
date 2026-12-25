# -*- coding: utf-8 -*-
"""결산 확인 공통(읽은 자료만, 위하고 안 씀): 일반전표 + 매입매출장 → 손익·원가 줄, 계정 합 = 결산자료입력. 규칙은 한미 check_acct.py, 매입은 purchase_review_axtax.classify, 상각은 아이러브안과 dep_review 방식."""
import sys, os, json, re, math, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import purchase_review_axtax as PR
D = r"C:\hometax-axtax\debug_explore" + "\\"
GL = {"피티솔루션": D + r"피티솔루션_결산\gl_2026.json", "도화기술": D + r"도화기술_감가상각\gl_2026.json"}
J = lambda f: json.load(open(f, encoding="utf-8")); n = lambda v: int(float(v or 0)); s = lambda v: str(v or "").strip()
src = open(D + r"한미에프앤에프결산\check_acct.py", encoding="utf-8").read()
ns = {"re": re}; exec(re.search(r"^RULES = \[.*?^\]", src, re.S | re.M).group(0), ns); RULES = ns["RULES"]   # 낱말 규칙은 한미 것 그대로
PAY = {"직원급여", "상여금", "임금", "연구원 급여", "경상연구급여", "퇴직급여"}
REV = {"공사수입금", "수입수수료", "이자수익", "배당금수익", "잡이익", "투자자산처분이익", "대손충당금환입"}

def load(firm):
    d = J(D + rf"피티솔루션_결산\다시읽기_{firm}.json"); L = []
    for r in J(GL[firm]):
        a = s(r["cd_acctit"])
        if r["da_date"] and (a[:1] in "4568" or a[:2] in ("90", "91", "93", "96", "99") and a[:3] not in ("962", "964")):
            L.append(dict(src="일반", date=str(r["da_date"]), no=s(r["no_acct"]), code=a, nm=s(r["nm_acctit"]), rem=s(r["nm_remark"]), tr=s(r["nm_trade"]), cha=n(r["mn_bungae1"]), dae=n(r["mn_bungae2"]), typ=""))
    inv = [l for l in d["lines"] if l.get("nm_mth2") and l.get("ty_mth2")]
    for l in inv:
        a = s(l["cd_acctit"]); buy = l["ty_mth"] == 2
        amt = n(l["mn_mnam"])
        L.append(dict(src="매입매출", date=l["da_date"], no=s(l["no_acct"]), code=a, nm=s(l["nm_acctit"]), rem=s(l["nm_good"]), tr=s(l["nm_trade"]), cha=amt if buy else 0, dae=0 if buy else amt, typ=l["nm_mth2"]))
    return d["grid"], inv, L

def sums(L):
    t = collections.Counter()
    for x in L: t[(x["code"], x["nm"])] += x["cha"] - x["dae"]
    return t

def acct_marks(L):
    key = lambda x: re.sub(r"[\d\s\-\.\(\)\[\]/,]+", "", x["rem"] or x["tr"])[:20]
    name = {x["code"]: x["nm"] for x in L}; dist = collections.defaultdict(collections.Counter)
    P = [x for x in L if x["code"][:1] in "4568" or x["code"][:1] == "9"]
    for x in P:
        x["k"] = key(x)
        if len(x["k"]) >= 2: dist[x["k"]][x["code"]] += 1
    out = []
    for x in P:
        why, sug, c = [], "", dist.get(x["k"])
        if c and len(c) > 1:
            top, m = c.most_common(1)[0]
            if top != x["code"] and m >= 2 and c[x["code"]] < m and not (name[top] in PAY and x["nm"] in PAY):
                why.append(f"① 같은 적요가 주로 {top} {name[top]}({m}건), 여기는 {c[x['code']]}건" + (" [원가↔판관]" if name[top] == x["nm"] else "")); sug = f"{top} {name[top]}"
        for pat, ok in RULES:
            g = re.search(pat, x["rem"] + " " + x["tr"])
            if g and x["nm"] not in ok and x["code"][:1] != "4": why.append(f"② '{g.group()}' → 보통 {'/'.join(sorted(ok))}"); break
            if g: break
        if x["nm"] in REV and (x["cha"] > 0 or x["dae"] < 0) or x["nm"] not in REV and (x["dae"] > 0 or x["cha"] < 0): why.append("③ 반대 방향(취소·환급인지)")
        if why: out.append({**x, "why": " / ".join(why), "sug": sug})
    return P, out

def buy_marks(inv):
    rows = [(i, {"일자": l["da_date"], "Code": s(l["cd_trade"]), "거래처": s(l["nm_trade"]), "유형": {54: "불공"}.get(l["ty_mth2"], s(l["nm_mth2"]).split(".")[-1]), "품명": s(l["nm_good"]), "공급가액": n(l["mn_mnam"]), "부가세": n(l["mn_vat"]), "합계": n(l["mn_sum"]), "차변계정": s(l["nm_acctit"])})
            for i, l in enumerate(inv) if l["ty_mth"] == 2]
    tax = [r for r in rows if inv[r[0]]["ty_mth2"] in (51, 52, 53, 54, 55)]
    return tax, PR.classify(tax)

def dep_rows(firm):
    out = []
    for r in J(D + rf"결산준비\자료\{firm}\fa_2026.json")["rows"]:
        if not r.get("cd_acctit"): continue
        k, m, dep, rate = s(r["nm_acctit"]), n(r["cnt_conts"]), n(r["mn_codepre"]), float(r["rt_depre"] or 0)
        out.append(dict(k=k, nm=s(r["nm_fixast"]), d=s(r["da_acquire"]), yrs=r.get("ty_conts"), rate=rate, m=m, meth=r.get("ty_deprecal"), base=n(r["mn_base"]) + n(r["mn_new"]), acc=n(r["mn_ftdepsum"]), dep=dep, cost=r["ty_cost"], ct=n(r["mn_ctdepre1"]), reg=n(r["mn_ctreg"])))
    return out
