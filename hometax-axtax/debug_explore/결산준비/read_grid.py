# -*- coding: utf-8 -*-
"""읽기만: 지금 탭(SACL0101 결산자료입력) → 조회 → '저장된데이터를 사용하시겠습니까?' 확인 → 그리드 → 자료\\<상호>\\<파일>.
인자: 해 끝달 파일   예) 2026 11 grid_확인_11.json / 2025 12 grid_2025.json
지난해는 기수를 바꾸지 않고 sacl0101·wongacfg 요청 주소의 gisu·기간만 page.route 로 바꿔 읽음.
★'저장된데이터' 는 '확인'만(취소 → 삭제 묻는 창). 매출원가 창은 wongacfg 가 [] 일 때만 '확인'. 전표추가·저장 안 누름."""
import sys, os, re, calendar
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
sys.stdout.reconfigure(encoding="utf-8")
import cfg, axtax_common as cm
from playwright.sync_api import sync_playwright
Y, M, OUTF = int(sys.argv[1]), int(sys.argv[2]), sys.argv[3]
N = f"{M:02d}"

def fix_url(u, cur):   # 2026 요청 → Y 요청
    if Y == cur: return u
    g0 = int(re.search(r"gisu=(\d+)", u).group(1)); g = g0 - (cur - Y)
    u = re.sub(r"gisu=\d+", f"gisu={g}", u)
    u = re.sub(rf"(?<=[=&]){cur}(\d{{4}})", lambda m: f"{Y}{m.group(1)}", u)   # 20260101·20261231 등
    u = re.sub(rf"dm_saend={Y}\d\d", f"dm_saend={Y}{N}", u)
    return u

with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
    sa = [x for x in real.pages if cfg.mine(x) and "SACL0101" in x.url]
    if len(sa) != 1: raise SystemExit(f"결산자료입력 탭 {len(sa)}개")
    sa = sa[0]
    if cm.is_login(sa): raise SystemExit("로그인 화면 — 멈춤")
    cur = int(re.search(r"(\d{4})\.01\.01", " ".join(sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText)).map(b=>b.innerText)"))).group(1))
    rx = re.compile(r"api\.wehago\.com/smarta/(sacl0101|common/wongacfg)")
    if Y != cur: sa.route(rx, lambda route: route.continue_(url=fix_url(route.request.url, cur)))
    try:
        dlg = lambda: sa.evaluate("()=>[...document.querySelectorAll('.dialog_data,.WSC_LUXDraggableDialog')].filter(e=>e.offsetWidth&&/매출원가코드 및 계정과목/.test(e.innerText)).length")
        def close_cost():   # 매출원가 창 오른쪽 위 X (글자 없는 버튼 중 가장 위·오른쪽) — X 는 저장 안 함
            bs = [x.bounding_box() for x in sa.locator(".WSC_LUXDraggableDialog:visible", has_text="매출원가코드 및 계정과목").last.locator("button").all() if not x.inner_text().strip()]
            bs = [x for x in bs if x]
            if not bs: raise SystemExit("매출원가 창 X 못 찾음")
            x = min(bs, key=lambda q: (q["y"], -q["x"])); sa.mouse.click(x["x"]+x["width"]/2, x["y"]+x["height"]/2)
        seen = 0
        for _ in range(15):   # 늦게(10초 넘게도) 뜨는 매출원가 창 X(저장 안 함, 화면지도 1354)
            if dlg():
                close_cost(); seen += 1
            elif seen: break
            sa.wait_for_timeout(1000)
        print("매출원가 창 닫음", seen, "번, 지금 떠 있음", dlg())
        if dlg(): close_cost(); sa.wait_for_timeout(1500); print("한 번 더 닫음 →", dlg())
        mon = [i for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
        if len(mon) == 2 and mon[1].input_value() != N:
            mon[1].click(); sa.keyboard.press("Control+A"); sa.keyboard.type(N); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
        mon = [m.input_value() for m in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", m.input_value() or "")]
        if mon != ["01", N]:
            sa.screenshot(path=cfg.p("read_grid_기간.png")); print([ (i.get_attribute("class") or "")[:30]+"="+(i.input_value() or "") for i in sa.locator("input:visible").all()][:10])
            raise SystemExit(f"기간 칸 {mon}")
        cfgs, hits = [], []
        sa.on("response", lambda r: cfgs.append(r) if "common/wongacfg" in r.url and r.request.method == "GET" else None)
        sa.on("response", lambda r: hits.append(r) if "/smarta/sacl0101/?" in r.url else None)
        for _ in range(5):   # 기간 바꾸면 매출원가 창이 다시 뜸
            if dlg(): close_cost(); print("기간 바꾼 뒤 매출원가 창 닫음")
            sa.wait_for_timeout(1000)
        try: sa.locator("button:visible", has_text="조회").first.click(timeout=8000)
        except Exception:   # 가리는 창 — 화면 남기고 멈춤
            sa.screenshot(path=cfg.p("read_grid_막힘.png"))
            print("가리는 것:", sa.evaluate("()=>[...document.querySelectorAll('div')].filter(e=>e.offsetWidth>300&&e.offsetHeight>150&&getComputedStyle(e).position=='fixed').map(e=>e.className.slice(0,50)+' | '+e.innerText.slice(0,120).replace(/\\s+/g,' '))"))
            raise SystemExit("조회 버튼이 가려짐 — 화면 그림 자료 폴더")
        sa.wait_for_timeout(4000)
        if dlg():
            if not cfgs or any(r.json() != [] for r in cfgs): raise SystemExit("매출원가 창에 설정 있음 — 사람 확인")
            b = sa.locator(".dialog_data button.SAOverConfirm:visible", has_text="확인").first.bounding_box()
            sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); sa.wait_for_timeout(4000)
        conf = sa.locator(".WSC_LUXConfirm:visible", has_text="저장된데이터를 사용하시겠습니까")
        if conf.count() == 1:
            b = conf.locator("button", has_text="확인").first.bounding_box(); sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); print("저장된데이터 사용(확인)")
        else: print("저장된데이터 창 없음 — 장부 값")
        sa.wait_for_timeout(8000)
        rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
        if len(rows) < 10 or not any("매출액" in r["nm_item"] for r in rows): raise SystemExit(f"그리드 {len(rows)}줄 이상함")
        if not any(f"dm_saend={Y}{N}" in r.url for r in hits): raise SystemExit(f"{Y} {N}월까지 응답 아님: " + str([r.url[-90:] for r in hits]))
        cfg.save(OUTF, [{k: r.get(k) for k in ("nm_item", "p0", "p1", "p2")} for r in rows])
        print(Y, f"1~{N}월", len(rows), "줄 저장", OUTF)
    finally:
        if Y != cur: sa.unroute(rx)
