import sys,json,collections;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM="대진메탈"; D=r"C:\hometax-axtax\debug_explore\대진메탈급여"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(W.CDP).contexts[0]; sa=W.open_slip(c)
    try:
        G=W.show_period(sa,"1101","1231"); n=-1
        while len(G)!=n: n=len(G); sa.wait_for_timeout(2000); G=sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    finally: sa.close()
old=json.load(open(D+r"\일반전표_11-12_삭제전.json",encoding="utf-8"))
k=lambda g:(g.get("da_date"),str(g.get("no_acct")),g.get("cd_acctit"),str(g.get("cd_trade") or "").strip(),int(g.get("mn_bungae1") or 0),int(g.get("mn_bungae2") or 0),g.get("nm_remark"))
sal=lambda g:g.get("da_date") in(20261224,20261225)
print("11~12월 다른 전표 그대로",collections.Counter(k(g) for g in G if not sal(g))==collections.Counter(k(g) for g in old if not sal(g)),len(old),"→",len(G))
S=[g for g in G if sal(g)]
for g in S: print(g["da_date"],g["no_acct"],g["cd_acctit"],g["nm_acctit"],g.get("mn_bungae1") or 0,g.get("mn_bungae2") or 0,g.get("nm_trade"),g.get("nm_remark"))
f=lambda x:sum(int(g.get(x) or 0) for g in S); print("차변",f("mn_bungae1"),"대변",f("mn_bungae2"),"급여 총액 같음",f("mn_bungae1")==61601900,"미지급금=차인",sum(int(g.get("mn_bungae2") or 0) for g in S if g["cd_acctit"]=="25300")==52192870)
json.dump(G,open(D+r"\일반전표_11-12_전송후.json","w",encoding="utf-8"),ensure_ascii=False)
a,b=collections.Counter(k(g) for g in G if not sal(g)),collections.Counter(k(g) for g in old if not sal(g))
print("없어진 줄",sum((b-a).values()),"늘어난 줄",sum((a-b).values())); plus=a-b
ids={g.get("sq_acttax2") for g in old}; N=[g for g in G if g.get("sq_acttax2") not in ids and not sal(g)]
print("새 번호 줄",len(N),collections.Counter((g.get("user_id"),str(g.get("dt_insert"))[:16],g.get("no_exter2"),g["da_date"]//100) for g in N))
print(collections.Counter(g.get("nm_acctit") for g in N).most_common(8))
