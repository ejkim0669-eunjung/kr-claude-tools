# -*- coding: utf-8 -*-
"""조회만: 피티솔루션 2026 1~12월 홈택스 합계표 ↔ 위하고 다시읽기 자료. 도화기술_결산대조/run.py hometax 와 같은 부품. 사용: python -I hometax_pt.py"""
import sys, os, json, datetime
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import settlement_check_axtax as S
HERE = os.path.dirname(os.path.abspath(__file__)); FIRM, N, Y = "피티솔루션", 12, 2026
hf = os.path.join(HERE, f"홈택스_{FIRM}_{datetime.date.today():%Y%m%d}.json"); biz = S.find_biz(FIRM)
base = S.plan; S.plan = lambda n: base(11) + [("12월", 12, 12, None)]
d = json.load(open(os.path.join(HERE, "..", "피티솔루션_결산", f"다시읽기_{FIRM}.json"), encoding="utf-8"))
wp = S.compare(d["grid"], d["lines"], {}, {"card": {}, "cash": {}}, N, Y)[3]
ht = S.hometax_read(biz, FIRM, N, Y, wp, hf)
rows, rep, yellow, _ = S.compare(d["grid"], d["lines"], ht, S.card_cash(FIRM, N, Y), N, Y)
json.dump({"rows": rows, "rep": rep}, open(os.path.join(HERE, "홈택스대조_피티솔루션.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
print("\n".join(rep) or "모두 같음"); [print(r) for r in rows]
