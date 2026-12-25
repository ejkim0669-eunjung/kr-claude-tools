# -*- coding: utf-8 -*-
"""★쓰기(일회용): 피티솔루션 2026-12-15 전표 3번 현대건설 대변 12000 미수금 → 11200 공사미수금(피티솔루션_월자료\\fix_11.py 부품). 그날 전체 전후 대조."""
import sys, os, json
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "피티솔루션_월자료"))
import fix_11 as X
from playwright.sync_api import sync_playwright
W = X.W; full = lambda G: [(r["da_date"], r["no_acct"]) + X.tup(r) for r in G if r["da_date"]]
OLD = [("3", "10300", "98000", 73586720, "하104_현대건설"), ("4", "12000", "3761", 73586720, "하104_현대건설")]
X.JOB = {"1215:3": [("e", "12000", X.A, "11200")]}
with sync_playwright() as p:
    sa = W.open_slip(p.chromium.connect_over_cdp(W.CDP).contexts[0]); sa.bring_to_front()
    G = W.show_period(sa, "1215", "1215"); a = full(G)
    if [x[2:] for x in a if x[1] == "3"] != OLD: sys.exit("전표가 승인받은 내용과 다름 — 멈춤")
    json.dump(G, open(os.path.join(H, "수정전_1215.json"), "w", encoding="utf-8"), ensure_ascii=False)
    X.do(sa, "1215:3")
    G = W.show_period(sa, "1215", "1215"); b = full(G)
    want = [x[:3] + ("11200",) + x[4:] if x[1] == "3" and x[3] == "12000" else x for x in a]
    print("그날 줄", len(a), "→", len(b), "· 이 한 칸만 바뀜", sorted(b) == sorted(want), "·", [(r["cd_acctit"], r["nm_acctit"], r["nm_trade"]) for r in G if r["da_date"] and r["no_acct"] == "3"])
    sa.close()
