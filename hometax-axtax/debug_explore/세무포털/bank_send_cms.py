# 본점 통장(2.엑셀, cms 이체) '가능' 줄만 전표전송(★쓰기). 가능 줄 수가 인자와 같을 때만. 중복 줄은 건드리지 않음.
import sys, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_autoslip_send_axtax as au
from playwright.sync_api import sync_playwright
WANT = int(sys.argv[1])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sc = [x for x in c.pages if "SAAC0107" in x.url and x.title().endswith(" - 세무법인 역삼")][0]
    sc.bring_to_front()
    if sc.locator("input[type=password]").count(): raise SystemExit("로그인 화면")
    assert "cms 이체" in sc.locator("select").first.inner_text(), "계좌가 cms 이체 아님"
    au.bank_filter(sc, "가능")
    ok = sc.evaluate(au.BANK_ROWS, "1") or []
    print("가능 줄", len(ok), [r["key"][:8] for r in ok])
    if len(ok) != WANT:
        raise SystemExit(f"가능 {len(ok)}줄 ≠ {WANT} — 멈춤")
    sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); ids.forEach(i=>g.checkRow(i,true,false,true))}", [r["i"] for r in ok])
    chk = sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length")
    if chk != len(ok):
        raise SystemExit(f"체크 {chk} ≠ {len(ok)} — 멈춤")
    sc.locator("button#TRANSDATA:visible").click()
    au.click_dialog(sc, r"^\s*확인\s*$"); au.click_dialog(sc, r"^\s*전표전송\(Tab\)\s*$"); au.click_dialog(sc, r"^\s*확인\s*$")
    sc.wait_for_timeout(2000)
    au.bank_filter(sc, "가능")
    print("남은 가능", len(sc.evaluate(au.BANK_ROWS, "1") or []))
    au.bank_filter(sc, "중복")
    print("중복(그대로 둠)", len(sc.evaluate(au.BANK_ROWS, "4") or []))
