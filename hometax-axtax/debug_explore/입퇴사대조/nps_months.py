"""한 회사의 최근 석 달(1쪽) 연금 2차 결정 명단을 달끼리 비교(읽기만). python -I nps_months.py 명단번호 [코드 …]  → 대상 코드가 있는 달, 달마다 늘고 준 사람(사원코드)"""
import sys,json,os; R=r"C:\hometax-axtax"; sys.path.insert(0,R); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl; from playwright.sync_api import sync_playwright
import nps_edi_axtax as m
no=sys.argv[1]; cds=sys.argv[2:]; E=json.load(open(R+r"\debug_explore\입퇴사대조\사원.json",encoding="utf-8"))[no]["emp"]
ws=openpyxl.load_workbook(R+r"\debug_explore\입퇴사대조\추가명단.xlsx").active
B="".join(c for c in str([x for x in ws.iter_rows(min_row=2,values_only=True) if str(x[0])==no][0][2]) if c.isdigit())+"0"
S="nexacro.getApplication().mainframe.VFrameSet.FrameSdi"; F=S+".form"
code=lambda n,b:next((e["cd"] for e in E if e["birth"]==b and e["name"][:2]==n[:2]),"미등록(%s년생)"%b[:2])
with sync_playwright() as p:
    g=m.get_nps(p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]); m.time=type("T",(),{"sleep":staticmethod(lambda s:g.wait_for_timeout(s*1000))})
    if m.is_login_page(g): raise SystemExit("로그인 필요")
    cur=lambda:g.evaluate("()=>{try{return JSON.parse(localStorage.getItem('gdsUser')||'{}').bplcMngNo||''}catch(e){return ''}}")
    if cur()!=B:
        g.evaluate(f"()=>{{if(!{S}.ChangeBusi){F}.divHeader.form.divHeader.form.btnChangeBusi.click()}}"); g.wait_for_timeout(4000)
        g.evaluate("(b)=>{const q="+S+".ChangeBusi.form.divPopBg.form.divPopWork.form;q.dsSearch.setColumn(0,'bplcMngNo',b);q.fnChangeLoginTran()}",B)
        for _ in range(15):
            g.wait_for_timeout(1000)
            try:
                if cur()==B: break
            except Exception: pass
        else: raise SystemExit("전환 실패")
        g.wait_for_timeout(3000)
    m.open_menu_m08010000(g); W=F+".divWork_M08010000.form.divWork.form"
    M=[]; PG=os.environ.get('PG')   # PG=쪽: 2026-01-01 부터 다시 조회해 그 쪽(10줄)을 읽음
    if PG: g.evaluate("([s,n])=>{const w="+W+";w.dsSearch.setColumn(0,'startDate',s);w.fnSearch(n,'Y')}",["20260101",int(PG)]); g.wait_for_timeout(5000)
    for x in m.get_ed08_rows(g)[:int(os.environ.get('N','3'))]:
        g.evaluate("()=>{const f="+F+";if(f.divWork_M08010200){try{f.divWork_M08010200.destroy()}catch(e){}}}"); g.wait_for_timeout(1500)
        r=m.open_ed08(g,x["row"])
        assert r["bplcMngNo"]==B
        L=g.evaluate("()=>{const l="+F+".divWork_M08010200.form.divWork.form.tab00.Tabpage1.form.dsRdList2,o=[];for(let i=0;i<l.rowcount;i++)o.push([String(l.getColumn(i,'jnprNm')),String(l.getColumn(i,'errno')).slice(0,6)]);return o}")
        M.append((r["dcsnYm"],{code(*z) for z in L},len(L)))
    for ym,s,n in M: print(ym,n,"명",{c:c in s for c in cds})
    for (a,sa,_),(b,sb,_) in zip(M,M[1:]): print(b,"→",a,"늘어남",sa-sb,"빠짐",sb-sa)
