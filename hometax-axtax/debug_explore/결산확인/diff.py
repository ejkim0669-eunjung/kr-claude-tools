import sys; sys.path[:0]=[r"C:\hometax-axtax\debug_explore\결산확인",r"C:\hometax-axtax"]
import core as C, settlement_check_axtax as S, wehago_card_cash_match_axtax as wc
d=C.J(C.D+r"피티솔루션_결산\다시읽기_피티솔루션.json"); L=[x for x in d["lines"] if x.get("ty_col") is None]
mo=lambda x:int(wc.month_of(x["dm_gubun"])[5:]); n=lambda v:round(v or 0)
for k,v in C.J("홈택스_피티솔루션_20261224.json").items():
    c,g,p=k.split("|"); a,b=map(int,p.split("-"))
    W=[x for x in L if x["ty_mth"]==(1 if g=="매출" else 2) and x["ty_mth2"] in S.TYPES[(c,g)] and a<=mo(x)<=b]
    w=(len(W),sum(n(x["mn_mnam"]) for x in W),sum(n(x["mn_vat"]) for x in W)); h=(v["매수"],v["공급가액"],v.get("세액") or 0)
    print(k,"같음" if w==h else ("다름 위하고-홈택스",[x-y for x,y in zip(w,h)]))
