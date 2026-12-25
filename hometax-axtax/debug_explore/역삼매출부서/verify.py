"""재조회 뒤 줄마다 골라 서버 응답(분개)의 부서·차변계정 ↔ plan.json (읽기만). 인자 N = 앞 N줄만."""
import sys, json, os, time, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_autoslip_send_axtax as au
H = os.path.dirname(os.path.abspath(__file__)); t0 = time.time()
A = json.load(open(os.path.join(H, "plan.json"), encoding="utf-8")); A = [x for x in A if not {"112", "00007000"} & set(sys.argv) or (x["o11"] and set(x["o11"][0]) & set(sys.argv))]; sys.argv = [a for a in sys.argv if a not in ("112", "00007000")]; N = int(sys.argv[1]) if len(sys.argv) > 1 else 999
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]; c.set_default_timeout(8000)
    sc = [x for x in c.pages if "SAAC0103" in x.url and x.title().endswith(" - 세무법인 역삼")][0]; sc.bring_to_front()
    au.query(sc, au.SIMPLE["전자세금계산서"])
    G = {r[0]: r for r in sc.evaluate("()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);r.push([v.da_sbook+'-'+v.sq_sbook,i,String(v.gj_gubun)])}return r}")}
    print("관리 표시", collections.Counter((bool(x["o11"]), G[x["key"]][2]) for x in A))
    res = collections.Counter(); bad = []
    for n, x in enumerate(A[:N]):
        i = G[x["key"]][1]
        try:
            with sc.expect_response(lambda r: "saac0103" in r.url and r.request.method == "GET", timeout=5000) as rr:
                sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setCurrent({{itemIndex:{i}, column:'gj_gubun'}})}}")
            j = rr.value.json()
        except Exception as e: bad.append((x["nm"], "응답 없음")); continue
        j = j.get("resultData", j); L = j.get("result1") or []
        if N < 5: print(rr.value.url.split("?")[0][-50:], [{k: v for k, v in r.items() if k in ("cd_dept", "nm_dept", "cd_acctit", "ty_gubn", "sq_sbook", "cd_trade")} for r in L][:4] if isinstance(L, list) else str(L)[:600])
        else:
            want = x["o11"][0] if x["o11"] else None
            d = {(r.get("cd_dept") or "").strip() for r in L}; cha = {r["cd_acctit"] for r in L if str(r.get("ty_gubn")) == "3"}; tr = {str(r["sq_sbook"]) for r in L}
            ok = tr == {x["key"].split("-")[1]} and ((d == {want[1]} and cha == {want[0] + "00"}) if want else (d == {""} and cha == {"10800"}))
            res[ok] += 1
            if not ok: bad.append((x["nm"], sorted(d), sorted(cha), tr == {x["key"].split("-")[1]}))
    print(res, bad[:8])
print(f"{time.time()-t0:.0f}초")
