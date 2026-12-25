"""취득·상실신고 접수 기록 조회(읽기만). python -I sangsil.py nps|nhis 명단번호   (담당거래처 명단 번호, 회사 전환까지)"""
import sys,os,json; R=r"C:\hometax-axtax"; sys.path.insert(0,R); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_payroll_check_axtax as pc
k,no=sys.argv[1],int(sys.argv[2]); biz=[b for i,n,b in pc.load_targets({no})][0]
E=json.load(open(os.path.join(R,"debug_explore","입퇴사대조","사원.json"),encoding="utf-8"))[str(no)]["emp"]
def code(s):   # 이름 대신 사원코드로만 출력
    for e in E: s=s.replace(e["name"],f"<코드{e['cd']}>")
    return s
def nps(ctx):
    import nps_edi_axtax as m
    g=m.get_nps(ctx); S="nexacro.getApplication().mainframe.VFrameSet.FrameSdi"; F=S+".form"; B=biz+"0"
    if m.is_login_page(g): raise SystemExit("국민연금 로그인 필요")
    cur=lambda:g.evaluate("()=>{try{return JSON.parse(localStorage.getItem('gdsUser')||'{}').bplcMngNo||''}catch(e){return ''}}")
    if cur()!=B:
        g.evaluate(f"()=>{{if(!{S}.ChangeBusi){F}.divHeader.form.divHeader.form.btnChangeBusi.click()}}"); g.wait_for_timeout(4000)
        g.evaluate("(b)=>{const q="+S+".ChangeBusi.form.divPopBg.form.divPopWork.form;q.dsSearch.setColumn(0,'bplcMngNo',b);q.fnChangeLoginTran()}",B)
        for _ in range(15):
            g.wait_for_timeout(1000)
            try:
                if cur()==B: break
            except Exception: pass
        else: raise SystemExit("국민연금 전환 실패")
        g.wait_for_timeout(3000)
    g.evaluate(f"()=>{F}.gfnOpenMenu('M05040000')"); g.wait_for_timeout(5000)
    W=F+".divWork_M05040000.form.divWork.form"; out=[]
    for n in range(1,10):
        g.evaluate("(n)=>{const w="+W+";w.dsSearch.setColumn(0,'startDate','20260101');w.fnSearch(n,'Y')}",n); g.wait_for_timeout(4000)
        t,o=g.evaluate("()=>{const w="+W+",d=w.dsList1,o=[];for(let i=0;i<d.rowcount;i++)o.push(['rcptnYmd','wediTmpltNmDetail','ntpsSttsCnt','hlisSttsCnt','emisSttsCnt','iaciSttsCnt','wediSnrSttsCd'].map(c=>String(d.getColumn(i,c))));return [w.dsPageInfo.getColumn(0,'totRowCnt'),o]}")
        out+=o
        if not o or len(out)>=int(t or 0): break
    print("국민연금 신고 총",t,"읽음",len(out),"(접수일|서식|연금|건강|고용|산재|상태)"); [print("  "+code("|".join(x))) for x in out]
def nhis(ctx):
    import nhis_edi_list_axtax as L, nhis_edi_axtax as m
    main=L._PG=m.get_main(ctx); f=[x for x in json.load(open(L.FIRMS_JSON,encoding="utf-8")).values() if x[5].startswith(biz)]
    if len(f)!=1: raise SystemExit(f"건강 사업장 {len(f)}개")
    f=f[0]; L.close_pages(ctx,["webedi/xui","retrievePopupData"])
    if main.locator("input[type=password]").count() or not (f[5] in main.inner_text("body") or L.switch_firm(main,f)): raise SystemExit("건강 전환 실패/로그인 필요")
    L.wait(2); L.close_pages(ctx,["retrievePopupData"]); main.bring_to_front()
    main.evaluate("()=>{document.body.style.pointerEvents='auto';document.body.style.opacity='1'}")
    main.locator("a[href*=\"pageLinkPopup1('202')\"]").first.click(timeout=10000)
    for _ in range(25):
        L.wait(1); n=m.get_nxa(ctx)
        try:
            if n and n.evaluate("()=>window.application.GV_FIRM_SYM")==f[2] and n.evaluate("()=>!!("+L.NXF+".cal_from_date&&"+L.NXF+".ds_list)"): break
        except Exception: pass
    else: raise SystemExit("웹EDI 안 열림")
    L.wait(2)
    for a,b in (("20260925","20261225"),("20260625","20260924")):
        n.evaluate("([a,b])=>{const F="+L.NXF+";F.cal_from_date.set_value(a);F.cal_to_date.set_value(b);F.fn_command_search()}",[a,b]); L.wait(4)
        o=n.evaluate("()=>{const d="+L.NXF+".ds_list,o=[];for(let i=0;i<d.rowcount;i++)o.push(['WRT_CHASU','DOCNM','TOT_CNT','NORM_CNT','RET_CNT','NHIC_NORM_CNT','NPC_NORM_CNT','WRK_NORM_CNT','WRK_RET_CNT','KLWC_NORM_CNT','KLWC_RET_CNT'].map(c=>String(d.getColumn(i,c))).join('|'));return o}")
        print("건강 보낸문서",a,b,len(o),"건 (차수(날짜)|서식|접수|정상|반송|건강|연금|고용|고용반송|산재|산재반송)"); [print("  "+code(x)) for x in o]
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]; {"nps":nps,"nhis":nhis}[k](ctx)
