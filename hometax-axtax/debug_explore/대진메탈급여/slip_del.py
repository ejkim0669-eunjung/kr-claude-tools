"""대진메탈 회계전표처리 2026-12 한 줄 [전표삭제]. 인자 없음=창 글자만 보고 취소, --apply=확인 (2026-12-23 사용자 '삭제하고 새로')."""
import sys,re,json;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_slip_add_axtax as S, wehago_payroll_ledger_axtax as L
AP="--apply" in sys.argv; D=r"C:\hometax-axtax\debug_explore\대진메탈급여"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(S.CDP).contexts[0]; m=L.main_tab(c)
    sa,why=S.open_screen(c,m,"7278103528","대진메탈",menu="SWSA0106")
    if not sa: sys.exit(why)
    try:
        rows=S.query_tab(sa,"근로소득"); r=rows[-1]
        assert [r["ym_rvrs"],r["dt_pay"],r["dt_isu"]]==["202612","20261225","20261225"],r
        det=S.walk_details(sa,rows,len(rows)-1)
        old=json.load(open(D+r"\전표_12월_현재.json",encoding="utf-8"))[1][-1]
        K=("cd_acctit","nm_acctit","am_cha","am_dae","nm_rmk","nm_trade","cd_trade","fg_name")
        key=lambda g: sorted(str([x.get(k) or "" for k in K]) for x in g)
        a,b=det[-1]["grp4"],old["grp4"]; print("줄",len(a),len(b),"다른 칸",sorted({k for x,y in zip(a,b) for k in set(x)|set(y) if x.get(k)!=y.get(k)}))
        if key(a)!=key(b): print("지금",key(a)); print("전",key(b)); sys.exit("전표 내용이 아까와 다름")
        log=[]; sa.on("response",lambda x: log.append((x.request.method,x.status,x.url.split("?")[0][-40:],(x.request.post_data or "")[:300])) if x.request.method!="GET" and "smarta" in x.url else None)
        sa.get_by_role("button",name="전표삭제",exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(2000)
        sel=S.alive_dialogs(sa); print("창",[d.inner_text() for d in sel]); sa.screenshot(path=D+r"\전표삭제창.png")
        conf=sa.locator(".WSC_LUXConfirm:visible, ._isDialog:visible, .WSC_LUXDialog:visible"); print("확인창",conf.count(),[conf.nth(i).inner_text() for i in range(conf.count())])
        if not conf.count(): sys.exit("창 없음")
        b=conf.last.get_by_role("button"); print("버튼",b.all_inner_texts())
        if not AP: b.filter(has_text="취소").first.click(); sa.wait_for_timeout(1000); sys.exit("취소함")
        assert "삭제" in conf.last.inner_text()
        b.filter(has_text="확인").or_(b.filter(has_text="전표삭제")).first.click(); sa.wait_for_timeout(3000)
        print("뒤 창",[d.inner_text() for d in S.alive_dialogs(sa)]); print(log); S.close_alerts(sa)
    finally: sa.close()
