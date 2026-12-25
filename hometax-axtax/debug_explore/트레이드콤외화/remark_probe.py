"""조사용(읽기만): 9/1 전표 6번 줄 상태 + 적요 칸으로 옮겼을 때 현재 칸·편집칸 값."""
import sys; sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "트레이드콤코리아"
with sync_playwright() as p:
    sa = W.open_slip(p.chromium.connect_over_cdp(W.CDP).contexts[0]); sa.bring_to_front()
    print("창:", [t[:80] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    G = W.show_period(sa, "0901", "0901")
    ix = [i for i, r in enumerate(G) if r.get("sq_acttax2") in (14886, 14887)]
    for i in ix: print(i, {k: G[i].get(k) for k in ("sq_acttax2", "ty_gubn", "cd_acctit", "mn_bungae1", "mn_bungae2", "nm_remark")})
    print("칸 순서:", sa.evaluate("() => Grids.getActiveGrid().getDisplayColumns().map(c => c.name || c.fieldName)"))
    for i in ix:
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'nm_remark'}}); }}"); sa.wait_for_timeout(700)
        print("현재 칸:", sa.evaluate("() => Grids.getActiveGrid().getCurrent()"))
        sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(700)
        print("편집칸:", repr(sa.evaluate("() => { const e = document.activeElement; return e.tagName + '|' + (e.tagName === 'INPUT' && e.type !== 'password' ? e.value : ''); }")))
        sa.evaluate("() => Grids.getActiveGrid().cancel()")
