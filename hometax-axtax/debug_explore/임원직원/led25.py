"""읽기만: 계정별원장 2025 (기수 안 바꿈, POST 본문만 route) — 여러 코드. 인자: 회사 코드..."""
import sys,json,re;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
W.FIRM=sys.argv[1]; D=r"C:\hometax-axtax\debug_explore\임원직원"; Y=2025
def body(b):
    cur=int(re.search(r"gisu=(\d+)",b).group(1)); cy=int(re.search(r"start_slip_date=(\d{4})",b).group(1))
    for k,v in(("start_slip_date",f"{Y}0101"),("end_slip_date",f"{Y}1231"),("from_search_date",f"{Y}0101"),("to_search_date",f"{Y}1231"),("gisu",str(cur-(cy-Y))),("ym_insa",str(Y))): b=re.sub(rf"(?<![a-z_]){k}=[^&]*",f"{k}={v}",b)
    return b
def rt(r):
    b=r.request.post_data or ""
    r.continue_(post_data=body(b)) if "gisu=" in b and "start_slip_date=" in b else r.continue_()
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(W.CDP).contexts[0]; s,_=W.firm_tab(c,"account"); op=[s]
    try:
        bx=s.get_by_placeholder(re.compile("메뉴명을 입력")); bx.click(); bx.fill("계정별원장"); s.wait_for_timeout(1500)
        with c.expect_page(timeout=20000) as np: s.locator("a:visible,li:visible",has_text=re.compile(r"^\s*계정별원장\s*$")).first.click()
        sa=np.value; op.append(sa); sa.wait_for_load_state("domcontentloaded")
        for _ in range(15):
            sa.wait_for_timeout(1000)
            if "/account/SABK0107" in sa.url and sa.locator("button:visible",has_text="조회").count(): break
        sa.wait_for_timeout(1500)
        for x in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): x.click()
        got=[]; sa.on("response",lambda r: got.append(r) if "sabk0107" in r.url else None); sa.route(re.compile("sabk0107"),rt)
        sa.locator("button:visible",has_text="조회").last.click(); sa.wait_for_timeout(5000)
        codes=sorted(set(sa.evaluate("()=>[...document.querySelectorAll('div,td,span')].filter(e=>e.offsetParent&&/^\\d{3}$/.test(e.innerText.trim())).map(e=>e.innerText.trim())"))); print("목록",codes)
        for r in got:
            if "acctit" in r.url: 
                try: t=r.json(); print("계정목록",[(x.get("cd_acctit"),x.get("nm_acctit")) for x in (t if isinstance(t,list) else []) if str(x.get("cd_acctit"))[:1]=="8"][:12])
                except Exception as e: print("목록 응답",str(e)[:60])
        for code in sys.argv[2:]:
            cell=sa.locator("div,td,span",has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
            if not cell.count():
                sa.mouse.click(600,188); sa.wait_for_timeout(800); sa.keyboard.press("Control+A"); sa.keyboard.type(code); sa.keyboard.press("Enter"); sa.wait_for_timeout(1200)
                got.clear(); sa.locator("button:visible",has_text="조회").last.click(); sa.wait_for_timeout(4500)
                sa.evaluate("()=>[...document.querySelectorAll('._isDialog button')].filter(b=>b.offsetParent&&b.innerText.trim()==='확인').forEach(b=>b.click())"); sa.wait_for_timeout(500)
                if not cell.count(): sa.screenshot(path=D+rf"\{W.FIRM}_{code}_없음.png"); print("==",code,"2025 없음(목록에 안 나옴)"); continue
            if not [r for r in got if "jungi_slip" in r.url]: got.clear(); cell.first.click(); sa.wait_for_timeout(4000)
            js=[r for r in got if "jungi_slip" in r.url]
            if not js: print("==",code,"응답 없음"); continue
            R=js[-1].json(); got.clear(); json.dump(R,open(D+rf"\원장_{W.FIRM}_{code}_2025.json","w",encoding="utf-8"),ensure_ascii=False,default=str)
            print("==",code,len(R))
            for g in R:
                if g.get("da_date") and g.get("da_date_all"): print(g["da_date_all"],g.get("no_acct"),g.get("cd_acctit"),g.get("mn_bungae1") or g.get("mn_cha"),g.get("mn_bungae2") or g.get("mn_dae"),g.get("nm_trade"),g.get("nm_remark"))
            if R: print({k:v for k,v in R[min(1,len(R)-1)].items() if v not in(None,"",0)})
    finally:
        for x in op[::-1]:
            try: x.close()
            except Exception: pass
