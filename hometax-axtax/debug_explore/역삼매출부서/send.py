"""★쓰기: plan.json 줄만 전표전송(SAAC0103). 재조회 → 관리 표시·차변계정 대조가 다 맞아야 보냄. --apply 없으면 대조만."""
import sys, json, os, re, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_autoslip_send_axtax as au
H = os.path.dirname(os.path.abspath(__file__)); t0 = time.time()
P = {p["key"]: p["o11"][0] for p in json.load(open(os.path.join(H, "plan.json"), encoding="utf-8"))}
G = "()=>{const g=Grids.getActiveGrid();const r={};for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);r[v.da_sbook+'-'+v.sq_sbook]=[String(v.ty_jungstat),v.cd_acctit_cha,String(v.gj_gubun),v.cd_acctit_dae]}return r}"
def finish(sc):
    pre = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\(Tab\)\s*$"))
    if pre.count():
        t = sc.locator("body").inner_text()
        if f"{len(P)}건" not in t or "선택한 데이터를 전표전송하시겠습니까" not in t: raise SystemExit("예상 밖 창 — 멈춤")
        on = pre.first.evaluate("e=>{let n=e;for(let i=0;i<8&&n;i++){n=n.parentElement;if(n&&n.innerText.length>60)break}return [...n.querySelectorAll('input[type=checkbox]')].some(i=>i.checked)}")
        if on: raise SystemExit("'삭제전표 포함' 켜짐 — 멈춤")
        print("창0", au.click_dialog(sc, r"^\s*확인\(Tab\)\s*$", must="삭제전표를 포함하여 전송"))
    if sc.locator("button:visible", has_text=re.compile(r"^\s*전표전송\(Tab\)\s*$")).count(): print("창1", au.click_dialog(sc, r"^\s*전표전송\(Tab\)\s*$"))
    try: print("창2", au.click_dialog(sc, r"^\s*확인\s*$", secs=40))
    except au.Fail as e: sc.screenshot(path=os.path.join(H, "send_stop.png")); raise SystemExit(f"마지막 창: {e}")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "SAAC0103" in x.url and x.title().endswith(" - 세무법인 역삼")]
    if len(T) != 1 or au.is_login(T[0]): raise SystemExit("탭 확인")
    sc = T[0]; sc.bring_to_front()
    if "--resume" in sys.argv: finish(sc)   # 확인창이 떠 있는 데서 이어서
    au.query(sc, au.SIMPLE["전자세금계산서"]); R = sc.evaluate(G)
    bad = [k for k, (a, _) in P.items() if R.get(k) != ["1", a + "00", "1", "41200"]]
    extra = [k for k, v in R.items() if v[0] == "1" and k not in P]
    if "--resume" in sys.argv: print("전표확정", sum(R[k][0] == "2" for k in P), "/", len(P), "남은 확정가능", sum(v[0] == "1" for v in R.values())); raise SystemExit
    print("보낼 줄", len(P), "안 맞는 줄", len(bad), "계획 밖 확정가능", len(extra))
    if bad or extra: raise SystemExit("멈춤 — 안 보냄")
    if "--apply" not in sys.argv: raise SystemExit
    if sc.evaluate(au.CHECK_KEYS, list(P)) != len(P): raise SystemExit("체크 수 다름 — 안 보냄")
    sc.wait_for_timeout(1000); sc.locator("button#TRANS:visible").click(); sc.wait_for_timeout(1500)
    finish(sc)
    au.query(sc, au.SIMPLE["전자세금계산서"]); R = sc.evaluate(G)
    print("전표확정", sum(R[k][0] == "2" for k in P), "/", len(P), "남은 확정가능", sum(v[0] == "1" for v in R.values()))
print(f"{time.time()-t0:.0f}초")
