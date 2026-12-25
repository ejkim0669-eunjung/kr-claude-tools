# -*- coding: utf-8 -*-
"""읽기 검증(브라우저 안 씀): 시산표(SACL0104) 손익 계정 차변합·대변합 = 일반전표(SABK0102) 줄 합 + 매입매출장 그 계정 공급가.
매입매출 분개가 계정에 걸리는 방식이 다양해 '같음' 비율만 본다. 인자: 명단번호들"""
import sys, os, json, collections
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
import wehago_book_check_axtax as B
sys.stdout.reconfigure(encoding="utf-8")
D = os.path.join(os.path.dirname(os.path.abspath(__file__)), "자료")
for no in sys.argv[1:] or sorted(f[:-5] for f in os.listdir(D)):
    d = json.load(open(os.path.join(D, f"{no}.json" if not no.isdigit() else f"{int(no):03d}.json"), encoding="utf-8"))
    gl = collections.defaultdict(lambda: [0, 0])
    for r in d["gl"]:
        gl[r["cd_acctit"]][0] += int(r.get("mn_bungae1") or 0); gl[r["cd_acctit"]][1] += int(r.get("mn_bungae2") or 0)
    sa = {s.get("cd_acctit") for s in d["sales"] or []}
    c = collections.Counter()
    pl = {k for k, (is_pl, _) in B.sections(d["tb"]).items() if is_pl}   # 손익 묶음만(개인 9xx 보증금 등 이월 잔액 계정 빼기)
    for t in (d["tb"] or {}).get("main_rows") or []:
        a = str(t.get("cd_acctit") or "")
        if t.get("gubun") != 3 or a not in pl or a in sa:
            continue   # 매입매출 계정은 건너뜀(분개 줄을 이 자료로 못 봄)
        c["같음" if (round(t["l_prc"]), round(t["r_prc"])) == tuple(gl.get(a, (0, 0))) else "다름"] += 1
    print(no, dict(c))
