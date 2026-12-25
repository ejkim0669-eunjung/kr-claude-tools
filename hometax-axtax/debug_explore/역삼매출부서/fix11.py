"""★쓰기: 본점 매입매출전표(SABK0103) 11/30 부서 빈 5건 → 이전 담당 부서(사용자 승인 2026-12-24). 인자 N = 이번에 넣을 최대 건수, 0 = 확인만."""
import sys, json, os, re, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yeoksam_ar_axtax as Y, wehago_research_salary_axtax as W, ilove_slip_axtax as L
L.YEAR = 2026; H = os.path.dirname(os.path.abspath(__file__)); t0 = time.time()
TODO = {"50009": ("0000000441", "00001000"), "50010": ("0000001167", "00008000"), "50011": ("0000001132", "00008000"), "50012": ("0000000309", "00008000"), "50013": ("0000000299", "00008000")}
N = int(sys.argv[1])
def stop(sa, m): sa.screenshot(path=os.path.join(H, "fix_stop.png")); raise SystemExit("멈춤: " + m)
def find(R, no):
    i = [k for k, r in enumerate(R) if str(r["da_date"]) == "20261130" and str(int(r["no_acct"])) == no and r["cd_trade"] == TODO[no][0] and str(r["ty_mth2"]) == "11"]
    if len(i) != 1: raise SystemExit(f"{no} 줄 {len(i)}개")
    return i[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "SABK0103" in x.url and Y.tab_title_ok(x.title())]; assert len(T) == 1
    sa = T[0]; sa.bring_to_front(); log = []
    sa.on("request", lambda r: log.append((r.method, r.url.split("?")[0][-40:], re.findall(r"(?:cd_dept|no_acct|cd_trade)=[^&]*", r.post_data or ""))) if r.method in ("PUT", "POST") and "/smarta/" in r.url else None)
    x = sa.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$"))
    if x.count() == 1: x.first.click(); sa.wait_for_timeout(800)   # 남은 코드도움 창(버튼으로만, Esc 키 금지)
    R = L.query(sa, 11)[0]; n0 = len(R); done = 0
    for no, (tr, code) in TODO.items():
        i = find(R, no); now = (R[i].get("cd_dept") or "").strip()
        if now == code or done >= N: continue
        if now: stop(sa, f"{no} 이미 다른 부서")
        cv = sorted([b for b in (e.bounding_box() for e in sa.locator("canvas:visible").all()) if b], key=lambda b: b["y"])[0]
        sa.mouse.click(cv["x"] + 240, cv["y"] + 41); sa.wait_for_timeout(600)
        if not sa.evaluate("() => Grids.getActiveGrid().getColumns().some(c => c.name === 'nm_good')"): stop(sa, "위 표가 활성 아님")
        sa.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow:{i}, column:'gj_gubun'}})}}"); sa.wait_for_timeout(1000)
        xy = sa.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); const h=[]; for(let y=2;y<900;y+=3)for(let x=600;x<1700;x+=6){{const r=g.mouseToIndex(x,y); if(r&&r.dataRow==={i}&&r.fieldName==='gj_gubun')h.push([x,y])}}
            if(!h.length)return null; const a=h.map(q=>q[0]),b=h.map(q=>q[1]); return [(Math.min(...a)+Math.max(...a))/2,(Math.min(...b)+Math.max(...b))/2]}}""")
        if not xy: stop(sa, "관리 칸 위치 없음")
        sa.mouse.click(cv["x"] + xy[0], cv["y"] + xy[1]); sa.wait_for_timeout(1500)
        cur = sa.evaluate("()=>{const g=Grids.getActiveGrid(),c=g.getCurrent(),v=g.getDataProvider().getJsonRow(c.dataRow);return [c.column,String(v.no_acct),v.cd_trade]}")
        if cur[0] != "gj_gubun" or str(int(cur[1])) != no or cur[2] != tr: stop(sa, f"다른 줄 {cur}")
        f = sa.locator("span.fakeinput:visible", has_text="부서코드, 부서명으로 검색")
        if f.count() != 1: stop(sa, f"부서 칸 {f.count()}개")
        f.first.click(); sa.wait_for_timeout(500); sa.keyboard.type(code, delay=60); sa.wait_for_timeout(700); sa.keyboard.press("Enter")
        b = sa.get_by_role("button", name=re.compile(r"^확인\(enter\)$")).filter(visible=True)
        for _ in range(16):
            sa.wait_for_timeout(500)
            if b.count(): break   # 목록은 canvas 라 이름을 못 읽음 → 저장 요청 cd_dept 로 확인
        if b.count() != 1: stop(sa, f"코드도움 확인 {b.count()}개")
        sa.wait_for_timeout(1500); log.clear(); b.first.click()   # 목록이 채워지기 전에 누르면 저장 안 됨
        for _ in range(12):
            sa.wait_for_timeout(500)
            if any(m == "PUT" and f"cd_dept={code}" in q for m, _u, q in log): break
        else: stop(sa, f"{no} 저장 요청 없음")
        sa.wait_for_timeout(1200); done += 1; print(no, "→", code, log[-2:], flush=True)
        d = [t.strip()[:80] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
        if d: stop(sa, f"창 {d}")
    R = L.query(sa, 11)[0]; keys = {no: (R[find(R, no)].get("cd_dept"), R[find(R, no)].get("nm_dept")) for no in TODO}
    print("재조회 줄", n0, "→", len(R), keys); print("부서 빈 매출", sum(str(r["ty_mth2"]) == "11" and not (r.get("cd_dept") or "").strip() for r in R))
print(f"{time.time()-t0:.0f}초")
