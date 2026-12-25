"""본점 통장 다시 읽어 확정 아닌 줄과 같은 적요·거래처의 이전 처리 보기(읽기만)."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
W.firm_tab = Y.firm_tab
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if Y.tab_title_ok(x.title()) and re.search("SAAC0107|SABK", x.url)]
    print("본점 탭", [(x.title(), x.url[42:52]) for x in T]); sa = next((x for x in T if "SAAC0107" in x.url), None) or W.open_slip(c); sa.bring_to_front()
    if "SAAC0107" not in sa.url: sa.evaluate("()=>{location.hash=location.hash.replace(/S[A-Z]{3}\\d{4}/,'SAAC0107')}"); sa.wait_for_timeout(8000)
    R = [r for r in bank(sa) if r.get("da_sbook")]; save("bank", R)
K = ("da_sbook", "sq_sbook", "s_date2", "ty_jungstat", "cd_trade", "nm_trade", "nm_good", "deal_abstract", "nm_sang_acctit", "deposit_amount", "withdraw_amount", "deal_type", "manage")
old = {f"{r['da_sbook']}-{r['sq_sbook']}" for r in json.load(open(os.path.join(H, "bank_0735.json"), encoding="utf-8"))}
for r in R:
    if str(r["ty_jungstat"]) in ("1", "3", "4", "5"):
        print("새" if f"{r['da_sbook']}-{r['sq_sbook']}" not in old else "전", *(r.get(k) for k in K[:9]), "입금" if r["deposit_amount"] else "출금", r["deal_type"])
        if str(r["ty_jungstat"]) != "3": print("     이전", collections.Counter((x["cd_trade"], x["nm_trade"], x["nm_sang_acctit"]) for x in R if str(x["ty_jungstat"]) == "2" and (x["nm_good"] == r["nm_good"] or r["cd_trade"].strip() and x["cd_trade"] == r["cd_trade"])).most_common(4))
