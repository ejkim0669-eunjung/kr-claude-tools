"""★쓰기: 본점 전자세금계산서 매출(SAAC0103) 확정가능 줄에 plan.json 대로 부서·차변계정(112). 전표전송은 안 함.
인자: dept [부서코드…] | acct | check.  본보기 한 줄 넣기 → 같은 값 줄 체크 → 일괄변경 > 전체일괄변경."""
import sys, json, os, re, time, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_autoslip_send_axtax as au
H = os.path.dirname(os.path.abspath(__file__)); t0 = time.time()
P = {p["key"]: p["o11"][0] for p in json.load(open(os.path.join(H, "plan.json"), encoding="utf-8")) if p["o11"] and p["o11"] == p["o10"] and len(p["o11"]) == 1}
def stop(m): raise SystemExit("멈춤: " + m)
def rows(sc):
    return {r["da_sbook"] + "-" + str(r["sq_sbook"]): r for r in sc.evaluate("()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++)r.push(g.getValues(i));return r}")}
def focus(sc):
    if sc.locator("button#ALL:visible").count(): sc.mouse.click(8, 200); sc.wait_for_timeout(500)
    sc.locator("#GRID_TOP").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(300)
    sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)"); sc.wait_for_timeout(900)   # 체크가 남으면 아래 막대 때문에 표 높이가 바뀌어 누를 자리가 어긋남
def close_note(sc):   # 완료 안내 '확인' 하나만
    b = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))
    if b.count() == 1: print("  안내:", au.click_dialog(sc, r"^\s*확인\s*$")[:60])
def bulk(sc, col, item, name, model, keys):
    """model 줄 값(name)을 keys 전부에. 창의 항목·내용·건수가 예상과 다르면 닫고 멈춤."""
    ks = [model] + [k for k in keys if k != model]
    if sc.evaluate(au.CHECK_KEYS, ks) != len(ks): stop("체크 수 다름")
    if not au.click_cell(sc, model, col, "GRID_TOP"): stop("본보기 줄 없음")
    sc.wait_for_timeout(600)
    sc.locator("button:visible", has_text=re.compile(r"^\s*일괄변경\s*$")).first.click(); sc.wait_for_timeout(600)
    sc.locator("button#ALL:visible").click(); sc.wait_for_timeout(1500)
    confirm(sc, item, name, len(ks))
def confirm(sc, item, name, n):
    s = [x for x in sc.locator("select:visible").all() if "부서" in x.inner_text()]
    if item == "부서":
        if len(s) != 1: stop("항목 칸 없음")
        s[0].select_option(label="부서"); sc.wait_for_timeout(500)
    d = sc.locator("[class*=Dialog]:visible").filter(has_text="전체일괄변경").last
    got = d.evaluate("e=>[...e.querySelectorAll('input,select')].filter(x=>x.offsetParent).map(x=>x.value.trim())")
    ok = [item, name, str(n)] == got if item == "부서" else name in got + d.inner_text().split() and "계정과목" in " ".join(got) + d.inner_text()
    if not ok:
        sc.screenshot(path=os.path.join(H, "bulk_stop.png")); stop(f"창 내용 {got} / {au.mask(d.inner_text())} ≠ {[item, name, n]} (창은 그대로 둠)")
    d.locator("button:visible", has_text=re.compile(r"^\s*확인\(Enter\)\s*$")).click(); sc.wait_for_timeout(2500); close_note(sc); focus(sc)
def set_dept(sc, key, code):
    if not au.click_cell(sc, key, "gj_gubun", "GRID_TOP"): stop("줄 없음")
    sc.wait_for_timeout(1000)
    f = sc.locator("span.fakeinput:visible", has_text="부서코드, 부서명으로 검색")
    if f.count() != 1: stop(f"부서 칸 {f.count()}")
    f.first.click(); sc.wait_for_timeout(400); sc.keyboard.type(code, delay=50); sc.wait_for_timeout(600); sc.keyboard.press("Enter"); sc.wait_for_timeout(1500)
    b = sc.get_by_role("button", name=re.compile(r"^확인\(enter\)$")).filter(visible=True)
    for _ in range(16):   # 창이 늦게 뜰 때가 있음
        if b.count(): break
        sc.wait_for_timeout(500)
    if b.count() != 1: sc.screenshot(path=os.path.join(H, "dept_stop.png")); stop(f"코드도움 확인 {b.count()}개")
    b.first.click(); sc.wait_for_timeout(2000); focus(sc)
    if sc.evaluate(au.ROW_VAL, [key, "cd_dept"]) != code: stop("본보기 부서가 안 들어감")
def left(R):
    a = [k for k, (ac, d) in P.items() if (R[k]["cd_dept"] or "").strip() != d]; b = [k for k, (ac, d) in P.items() if R[k]["cd_acctit_cha"] != ac + "00"]
    return a, b
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]; c.set_default_timeout(8000)
    T = [x for x in c.pages if "SAAC0103" in x.url and x.title().endswith(" - 세무법인 역삼")]
    if len(T) != 1 or au.is_login(T[0]): stop("본점 SAAC0103 탭")
    sc = T[0]; sc.bring_to_front(); mode = sys.argv[1]
    if sc.locator("[class*=Dialog]:visible").filter(has_text="전체일괄변경").count(): confirm(sc, "부서", "김은정", 2)   # 시험 때 열어 둔 창
    focus(sc)
    if mode == "check": au.query(sc, au.SIMPLE["전자세금계산서"])   # 서버에서 다시 읽기
    R = rows(sc)
    if any(k not in R or R[k]["ty_jungstat"] != "1" for k in P): stop("계획 줄이 없거나 확정가능이 아님")
    if mode == "dept":
        G = collections.defaultdict(list)
        for k, (_, d) in P.items(): G[d].append(k)
        for d in (sys.argv[2:] or sorted(G)):
            R = rows(sc); todo = [k for k in G[d] if (R[k]["cd_dept"] or "").strip() != d]
            if any((R[k]["cd_dept"] or "").strip() for k in todo): stop(f"{d} 이미 다른 부서가 있는 줄")
            done = [k for k in G[d] if k not in todo]
            if todo and not done: set_dept(sc, todo[0], d); done = [todo.pop(0)]
            if todo: bulk(sc, "gj_gubun", "부서", rows(sc)[done[0]]["nm_dept"], done[0], todo)
            R = rows(sc); print(d, len(G[d]), "줄, 남음", sum((R[k]["cd_dept"] or "").strip() != d for k in G[d]), f"{time.time()-t0:.0f}초", flush=True)
    if mode == "one": set_dept(sc, sys.argv[2], P[sys.argv[2]][1]); print("한 줄 부서", sc.evaluate(au.ROW_VAL, [sys.argv[2], "nm_dept"]))
    if mode == "acct":
        ks = [k for k, (a, _) in P.items() if a == "112"]; todo = [k for k in ks if R[k]["cd_acctit_cha"] != "11200"]
        if any(R[k]["cd_acctit_cha"] != "10800" for k in todo): stop("차변이 108 아닌 줄")
        done = [k for k in ks if k not in todo]
        if todo and not done:
            print("한 칸:", au.bank_cell(sc, todo[0], "nm_acctit_cha", "112", grid="GRID_TOP")); focus(sc)
            if sc.evaluate(au.ROW_VAL, [todo[0], "cd_acctit_cha"]) != "11200": sc.screenshot(path=os.path.join(H, "acct_stop.png")); stop("본보기 계정이 11200 아님")
            done = [todo.pop(0)]
        if todo: bulk(sc, "nm_acctit_cha", "계정과목", rows(sc)[done[0]]["nm_acctit_cha"], done[0], todo)
    sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
    R = rows(sc); a, b = left(R)
    print(f"계획 {len(P)}줄: 부서 안 맞음 {len(a)}, 차변 안 맞음 {len(b)}; 확정가능", sum(r["ty_jungstat"] == "1" for r in R.values()))
    if mode == "check":
        N = [k for k, r in R.items() if r["ty_jungstat"] == "1" and k not in P]; print("계획 밖:", [(R[k]["nm_trade"], R[k]["cd_dept"], R[k]["nm_acctit_cha"]) for k in N])
        print(collections.Counter((R[k]["nm_acctit_cha"], R[k]["nm_dept"], R[k]["nm_acctit_dae"]) for k in P))
print(f"{time.time()-t0:.0f}초")
