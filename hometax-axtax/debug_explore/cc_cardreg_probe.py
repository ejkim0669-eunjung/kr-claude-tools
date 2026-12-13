# 신용카드(국세청)매입 화면을 열 때 뜨는 '신용카드매입 결제 계정 및 거래처등록' 창 조사(읽기만). 누르지 않음. 숫자는 9로 가림.
# 사용: python -I debug_explore\cc_cardreg_probe.py 명단번호 [keep]
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1]); keep = "keep" in sys.argv[2:]
SHOT = rf"C:\Users\admin\AppData\Local\Temp\claude\s\679629053878\scratchpad\cardreg_{row}.png"
m9 = lambda s: re.sub(r"\d", "9", str(s))
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == ("신용카드(국세청)", "매입")][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(8000)
        if sc.locator("text=매입 신용카드 안내").count():  # 안내 창만 '확인'으로 닫음('다시보지않기'는 안 누름)
            sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(3000)
        dlg = sc.evaluate("""()=>{const out=[];for(const d of document.querySelectorAll('div')){
            const t=d.innerText||''; if(t.includes('결제 계정') && t.length<4000 && d.offsetParent) out.push(d)}
            const d=out.sort((a,b)=>a.innerText.length-b.innerText.length).find(x=>x.querySelector('button'))||out[0];
            if(!d) return null;
            return {text:d.innerText, btns:[...d.querySelectorAll('button')].filter(b=>b.offsetParent).map(b=>b.innerText.trim()),
                    inputs:[...d.querySelectorAll('input')].filter(i=>i.offsetParent).map(i=>(i.type||'')+':'+(i.placeholder||'')+':'+(i.value?'입력됨':''))}}""")
        if not dlg:
            print("창 없음")
        else:
            print("창 글자:\n" + m9(dlg["text"])[:2500])
            print("버튼:", dlg["btns"]); print("입력칸:", dlg["inputs"][:40])
        try:
            g = sc.evaluate("()=>{const g=Grids.getActiveGrid();if(!g)return null;const n=g.getItemCount?g.getItemCount():g.getDataSource().getRowCount();"
                            "return {n, cols:g.getColumns().map(c=>(c.header&&c.header.text||c.name)+'='+c.name), rows:[...Array(n).keys()].map(i=>g.getValues(i))}}")
            if g:
                print("그리드 줄", g["n"]); print("칸:", g["cols"])
                F = ["nm_ftname", "cd_trade1", "nm_trade1", "ty_fttype", "cd_acctit", "nm_acctit", "cd_trade2", "nm_trade2"]
                for i, r in enumerate(g["rows"]):  # 카드번호는 끝 4자리 자리수만, 코드는 있음/빈칸만
                    print(f" {i+1:2d}", "카드번호", f"{len(str(r.get('no_ftnumber') or ''))}자리", "|",
                          " ".join(f"{f}={'빈칸' if not str(r.get(f) or '').strip() else (r.get(f) if f.startswith(('nm_','ty_')) else '있음')}" for f in F))
        except Exception as e:
            print("그리드 못 읽음", str(e)[:100])
        sc.screenshot(path=SHOT); print("화면", SHOT)
        if keep: sc.bring_to_front()
    finally:
        for x in ctx.pages if not keep else []:
            if "smarta" in x.url: x.close()
