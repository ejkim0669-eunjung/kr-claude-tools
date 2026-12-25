import re,json
p="fix57.py"; s=open(p,encoding="utf-8").read()
def rep(a,b):
    global s
    assert s.count(a)==1,(s.count(a),a[:70]); s=s.replace(a,b)
rep("#   python -I -u fix57.py 명단번호          : 읽기만","#   줄마다 to = 3(일반전표, 기본)·58(면세)·57(공제 그대로, 계정만). 58·57 은 매입매출전표로 다시 감. --max N = 앞 N줄만(시험)\n#   python -I -u fix57.py 명단번호          : 읽기만")
rep('if not T: raise SystemExit("고칠 줄이 남지 않음")\nPAY','for t in T: t.setdefault("to", "3")\nif "--max" in sys.argv: T = T[:int(sys.argv[sys.argv.index("--max") + 1])]\nif not T: raise SystemExit("고칠 줄이 남지 않음")\nPAY')
# 겹침: 같은 날·금액·상호 줄이 이번에 같이 안 지워지는 경우만 막음(중복전표 = 일자·금액·거래처)
rep('any(x["key"] not in want and x["da"] == r["da"] and x["total"] == r["total"] for x in rows)','any(x["key"] not in want and x["st"] == "2" and x["da"] == r["da"] and x["total"] == r["total"] and clean(x["nm"]) == clean(r["nm"]) for x in rows)')
rep('            amt = collections.Counter((t["da"], t["total"]) for t in T)\n','')
rep('if t["key"] in twin or amt[t["da"], t["total"]] > 1\n','if t["key"] in twin\n')
s=s.replace('gk(g)[2] not in PAY for g in gen0)','gk(g)[2] not in PAY and gk(g)[3] == clean(t["nm"]) for g in gen0)')
s=s.replace('gk(g)[2] not in PAY]]','gk(g)[2] not in PAY and gk(g)[3] == clean(t["nm"])]]')
rep('''ident = lambda r: (M.skey(r), str(r["ty_mth2"]), won(r["mn_sum"]), clean(r["nm_trade"]))''','''ident = lambda r: (M.skey(r), str(r["ty_mth2"]), won(r["mn_sum"]), clean(r["nm_trade"]))
        newid = lambda r, to: (str(r["da_date"]), to, won(r["mn_sum"]), 0 if to == "58" else won(r["mn_vat"]), clean(r["nm_trade"]))
        vat = collections.defaultdict(list)
        for r in before["cur"]: vat[sig(r["da_date"], r["mn_sum"], r["nm_trade"])].append(r)
        back = collections.Counter(newid(vat[sig(t["da"], t["total"], t["nm"])][0], t["to"]) for t in T if t["to"] != "3")   # 매입매출전표로 다시 가야 할 줄
        def sab_new():   # 남아 있어야 할 줄은 그대로 + 새 줄 = back
            now = [r for v in sabk(sa).values() for r in v]; left = keep.copy(); new = collections.Counter()
            for r in now:
                if left[ident(r)] > 0: left[ident(r)] -= 1
                else: new[newid(r, str(r["ty_mth2"])) if str(r["ty_mth2"]) != "58" else (str(r["da_date"]), "58", won(r["mn_sum"]), won(r["mn_vat"]), clean(r["nm_trade"]))] += 1
            return not +left and new == back''')
rep('''        if not sab_ok(): raise SystemExit("삭제 뒤''','''        if not (sab_new() if resume and back else sab_ok()) and not sab_ok(): raise SystemExit("삭제 뒤''')
rep('cell(sc, key, "ty_mth2", "3", "ty_mth2")','if want[key]["to"] != "57": cell(sc, key, "ty_mth2", want[key]["to"], "ty_mth2")')
rep('won(now[k2]["total"])) != ("3", want','won(now[k2]["total"])) != (want[k2]["to"], want')
rep('ok1 = sab_ok(); gen1','ok1 = sab_new() if back else sab_ok(); gen1')
rep('''        for t in T:
            exp[(''','''        for t in T:
            if t["to"] != "3": continue
            exp[(''')
rep('(r["st"], r["mth"]) == ("2", "3") for r in fin.values())','(r["st"], r["mth"], r["chacd"]) == ("2", want[k2]["to"], want[k2]["acct"] or want[k2]["cha"]) for k2, r in fin.items())')
rep('"기대", 2 * len(T)','"기대", sum(exp.values()), "| 매입매출전표 새 줄 기대", sum(back.values())')
open(p,"w",encoding="utf-8").write(s)
T=json.load(open("고칠줄.json",encoding="utf-8")); have={(t["idx"],t["key"]) for t in T}; n={}
for r in json.load(open("규칙판정.json",encoding="utf-8")):
    k=f"{r['da_sbook']}-{r['sq_sbook']}"; q="/".join(r["p"])
    if r["idx"]==68 and "58→57" in q: to,ac,w="58",None,"이전 전표 모두 면세(58)"
    elif r["idx"]==6 and "나이스정보" in r["nm_trade"] and r["cd_acctit_cha"]=="82200": to,ac,w="57","83100","이전 전표 지급수수료(공제 그대로, 계정만)"
    else: continue
    assert (r["idx"],k) not in have and r["ty_mth2"]=="57" and (r["idx"]!=6 or str(r["da_sbook"])>="20261001")
    T.append({"idx":r["idx"],"name":r["name"],"key":k,"da":str(r["da_sbook"]),"total":int(r["mn_total"]),"nm":r["nm_trade"],"cha":r["cd_acctit_cha"],"dae":r["cd_acctit_dae"],"acct":ac,"why":w,"to":to}); n[r["idx"]]=n.get(r["idx"],0)+1
json.dump(T,open("고칠줄.json","w",encoding="utf-8"),ensure_ascii=False,indent=1); print(n,len(T))
