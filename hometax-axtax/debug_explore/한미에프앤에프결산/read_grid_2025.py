# 읽기만: 한미 회계 홈 탭 하나를 2025 기수로 → 결산자료입력(SACL0101) 01~12 → grid_2025.json → 끝나면 2026 기수로 되돌림. 2026-12-17
# ★'저장된데이터를 사용하시겠습니까?' 는 확인만(취소 → 삭제 묻는 창이라 금지). 매출원가 창은 wongacfg 가 [] 일 때만 확인. 전표추가·저장 안 누름.
import sys, os, re, json; sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
from playwright.sync_api import sync_playwright
hdr = lambda x: " ".join(x.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))
def set_year(sa, y):   # wehago_invest_check_axtax.set_year 를 탭 하나에
    if f"{y}.01.01" in hdr(sa): return
    sa.mouse.click(29, 97); sa.wait_for_timeout(4000)
    m = re.search(r"\b0?(\d+)기\b", hdr(sa)); m2 = re.search(r"(\d{4})\.01\.01", hdr(sa))
    if not (m and m2): raise SystemExit(f"기수 머리 못 읽음: {hdr(sa)}")
    want = int(m.group(1)) + (y - int(m2.group(1)))
    sa.locator("button:visible", has_text=re.compile(r"^\s*\d+기\s*$")).first.click(); sa.wait_for_timeout(1500)
    it = sa.get_by_text(f"{want:02d}기", exact=True).locator("visible=true")
    if it.count() != 1: raise SystemExit(f"{want:02d}기 항목 {it.count()}개")
    it.first.click(); sa.wait_for_timeout(5000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    if f"{y}.01.01" not in hdr(sa): raise SystemExit(f"기수 바꾼 뒤 머리 {hdr(sa)}")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if re.search(r"/smarta/account\?wehagoT", x.url) and "한미에프" in x.locator("body").inner_text()[:3000]]
    assert len(sa) == 1, f"한미 회계 홈 탭 {len(sa)}개"; sa = sa[0]; sa.bring_to_front()
    try:
        set_year(sa, 2025); print("기수:", hdr(sa))
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        sa.locator("a#menu_5").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SACL0101.text_link").first.click(); sa.wait_for_timeout(6000)
        if "SACL0101" not in sa.url: raise SystemExit("결산자료입력으로 못 옮김")
        dlg = lambda: sa.evaluate("()=>[...document.querySelectorAll('.dialog_data')].filter(e=>e.offsetWidth).length")
        for _ in range(6):   # 늦게 뜨는 매출원가 창 X(저장 안 함)
            if dlg():
                b = sa.locator(".dialog_data button.WSC_LUXButton:visible").first.bounding_box(); sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2)
            sa.wait_for_timeout(1000)
        mon = [i for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
        if len(mon) == 2 and mon[1].input_value() != "12":
            mon[1].click(); sa.keyboard.press("Control+A"); sa.keyboard.type("12"); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
        mon = [i.input_value() for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
        if mon != ["01", "12"]: raise SystemExit(f"기간 칸 {mon}")
        cfg, hits = [], []
        sa.on("response", lambda r: cfg.append(r) if "common/wongacfg" in r.url and r.request.method == "GET" else None)
        sa.on("response", lambda r: hits.append(r) if "/smarta/sacl0101/?" in r.url else None)
        sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(4000)
        if dlg():
            if not cfg or any(r.json() != [] for r in cfg): sa.screenshot(path=os.path.join(HERE, "grid2025_cfg.png")); raise SystemExit("매출원가 창에 설정 있음 — 사람 확인")
            b = sa.locator(".dialog_data button.SAOverConfirm:visible", has_text="확인").first.bounding_box()
            sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); sa.wait_for_timeout(4000)
        conf = sa.locator(".WSC_LUXConfirm:visible", has_text="저장된데이터를 사용하시겠습니까")
        if conf.count() == 1:
            b = conf.locator("button", has_text="확인").first.bounding_box(); sa.mouse.click(b["x"]+b["width"]/2, b["y"]+b["height"]/2); print("저장된데이터 사용(확인)")
        else: print("저장된데이터 창 없음 — 장부 값")
        sa.wait_for_timeout(8000)
        sa.screenshot(path=os.path.join(HERE, "grid2025.png"))
        rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
        if len(rows) < 10 or not any("매출액" in r["nm_item"] for r in rows): raise SystemExit(f"그리드 {len(rows)}줄 이상함")
        if not any("dm_saend=202512" in r.url for r in hits): raise SystemExit("2025 12월까지 응답 아님: " + str([r.url[-80:] for r in hits]))
        json.dump([{k: r.get(k) for k in ("nm_item", "p0", "p1", "p2")} for r in rows], open(os.path.join(HERE, "grid_2025.json"), "w", encoding="utf-8"), ensure_ascii=False)
        print("2025 그리드", len(rows), "줄 저장")
    finally:
        try:
            sa.mouse.click(29, 97); sa.wait_for_timeout(3000); set_year(sa, 2026); print("2026 기수로 되돌림:", hdr(sa))
        except BaseException as e: print("★기수 되돌리기 실패 — 사람이 2026(16기)으로:", e)
