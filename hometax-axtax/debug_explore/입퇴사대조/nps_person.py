"""지금 국민연금 EDI 에 전환돼 있는 회사(명단 15번)의 월별 결정내역에서 한 사람이 어느 자료에 나오는지(읽기만).
python -I nps_person.py 사원코드 [시작YYYYMMDD] [문서 줄번호,…]  — 줄번호 없으면 문서 목록만"""
import sys,json; R=r"C:\hometax-axtax"; sys.path.insert(0,R); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import nps_edi_axtax as m
cd=sys.argv[1]; st=sys.argv[2]; PG=sys.argv[4] if len(sys.argv)>4 else '1'; rows=[int(x) for x in sys.argv[3].split(",") if x] if len(sys.argv)>3 else []
e=[x for x in json.load(open(R+r"\debug_explore\입퇴사대조\사원.json",encoding="utf-8"))["15"]["emp"] if x["cd"]==cd][0]
F="nexacro.getApplication().mainframe.VFrameSet.FrameSdi.form"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]; g=m.get_nps(c)
    m.time=type("T",(),{"sleep":staticmethod(lambda s:g.wait_for_timeout(s*1000))})
    if m.is_login_page(g): raise SystemExit("로그인 필요")
    m.open_menu_m08010000(g)
    W=F+".divWork_M08010000.form.divWork.form"
    print("기간 전",g.evaluate("()=>{const d="+W+".dsSearch,o=[];for(let i=0;i<d.colcount;i++)if(!/bplc|User/.test(d.getColID(i)))o.push(d.getColID(i)+'='+d.getColumn(0,i));return o}"))
    g.evaluate("(s)=>{const w="+W+";w.dsSearch.setColumn(0,'startDate',s);w.fnSearch("+PG+",'Y')}",st); g.wait_for_timeout(5000)
    L=g.evaluate("()=>{const d="+W+".dsList1,o=[];for(let i=0;i<d.rowcount;i++)o.push([i,d.getColumn(i,'rcptnYmd'),d.getColumn(i,'wediTmpltCd'),d.getColumn(i,'wediTmpltNm')].join(' '));return {o,t:"+W+".dsPageInfo?"+W+".dsPageInfo.getColumn(0,'totRowCnt'):null}}")
    print("총",L["t"]); print("\n".join(L["o"]))
    for r in rows:
        g.evaluate("()=>{const f="+F+";if(f.divWork_M08010200){try{f.divWork_M08010200.destroy()}catch(e){}}}"); g.wait_for_timeout(2000)
        x=m.open_ed08(g,r); print("== 줄",r,"결정년월",x and x["dcsnYm"])
        if "--탭3" in sys.argv:
            print("탭3:",g.evaluate("()=>{const t="+F+".divWork_M08010200.form.divWork.form.tab00;t.set_tabindex(2);return t.tabindex}")); g.wait_for_timeout(5000)
            print(g.evaluate("([nm])=>{const f="+F+".divWork_M08010200.form.divWork.form.tab00.Tabpage3.form,o=[];for(const k in f){let v;try{v=f[k]}catch(e){continue}if(v&&v._type_name==='Dataset'&&!/Popup|Page/.test(k)){o.push('·'+k+' 줄'+v.rowcount);for(let i=0;i<Math.min(v.rowcount,60);i++){const z=[];let hit=false;for(let j=0;j<v.colcount;j++){const q=String(v.getColumn(i,j));if(q===nm)hit=true;z.push(v.getColID(j)+'='+(q===nm?'<대상>':/Nm$/.test(v.getColID(j))&&/^[가-힣]{2,4}$/.test(q)&&/jnpr|name/i.test(v.getColID(j))?'○':q.replace(/\\d{6}-?[\\d*]{7}/g,'#')))}if(hit||v.rowcount<12)o.push((hit?' ★ ':'   ')+z.join('|'))}}}return o.join('\\n')}",[e["name"]]))
        print(g.evaluate("""([nm,b])=>{const o=[],seen=new Set();const go=(f,p,d)=>{if(!f||d>8||seen.has(f))return;seen.add(f);for(const k in f){let v;try{v=f[k]}catch(e){continue}if(!v||typeof v!=='object'||/^(parent|_)/.test(k))continue;
            if(v._type_name==='Tabpage'||(v._type_name==='TabpageControl'))o.push('탭 '+p+k+' '+v.text);
            if(v._type_name==='Dataset'){let h=[];for(let i=0;i<v.rowcount;i++){let s=[];for(let j=0;j<v.colcount;j++)s.push(v.getColID(j)+'='+v.getColumn(i,j));if(s.some(z=>z.endsWith('='+nm)))h.push(s.join('|').split(nm).join('<366>').replace(/(\\d{6})\\d{7}/g,'$1*'))}if(v.rowcount&&/^ds(Rd)?List/.test(k))o.push(p+k+' 줄'+v.rowcount+(h.length?' ★ '+h.join(' // '):''))}
            else if(v.form)go(v.form,p+k+'.',d+1);else if(/Tabpage|Div|Tab/.test(v._type_name||''))go(v,p+k+'.',d+1)}};go("""+F+""".divWork_M08010200.form,'',0);return o.join('\\n')}""",[e["name"],e["birth"]]))
