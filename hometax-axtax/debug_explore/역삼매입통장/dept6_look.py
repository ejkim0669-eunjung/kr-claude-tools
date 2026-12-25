"""dept6 가 멈춘 줄 상태 보기(읽기만)."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
W.firm_tab = Y.firm_tab
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    sa = W.open_slip(c); sa.bring_to_front(); rows = W.show_period(sa, "1201", "1231")
    print(len(rows))
    r = rows[49]; ex = [x for x in rows if str(x.get("cd_acctit")) == "10800" and (x.get("cd_dept") or "").strip() and str(x.get("ty_gubn")) == "4"][0]
    print({k: (r.get(k), ex.get(k)) for k in sorted(set(r) | set(ex)) if r.get(k) != ex.get(k)})
