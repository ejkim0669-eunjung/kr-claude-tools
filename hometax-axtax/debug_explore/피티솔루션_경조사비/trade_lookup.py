# 읽기만: 피티솔루션 일반전표 1~12월에서 박광옥 거래처코드·계정, 이미 들어간 경조사 줄 수(월별)
import sys, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "피티솔루션"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    G = W.show_period(sa, "0101", "1231")
    print("줄 수", len(G))
    k = collections.Counter((str(g.get("cd_trade") or "").strip(), str(g.get("cd_acctit")), str(g.get("nm_trade"))) for g in G if "박광옥" in str(g.get("nm_trade") or ""))
    print("박광옥 (코드, 계정, 이름): 줄수", dict(k))
    m = collections.Counter(str(g.get("da_date"))[4:6] for g in G if str(g.get("cd_acctit")) == "81300" and any(w in str(g.get("nm_remark") or "") for w in ("부의", "축의", "조의", "경조", "상", "결혼")))
    print("81300 경조 비슷한 적요 월별 줄수", dict(sorted(m.items())))
    s = collections.Counter(str(g.get("da_date"))[4:6] for g in G if str(g.get("cd_acctit")) == "13100")
    print("13100 선급금 월별 줄수", dict(sorted(s.items())))
    sa.close()
