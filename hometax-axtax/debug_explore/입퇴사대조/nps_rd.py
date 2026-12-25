"""국민연금 결정내역 보고서 창이 왜 비는지 보기(지금 회사, 전환·저장 안 함)."""
import sys,re,time; sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import nps_edi_axtax as m
hide=lambda s: re.sub(r"[가-힣]","가",re.sub(r"\d","9",s))
src=open(m.__file__,encoding="utf-8-sig").read()
with sync_playwright() as p:
    b=p.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=20000); ctx=b.contexts[0]; pg=m.get_nps(ctx); t=time.time()
    pg.on("response",lambda r: print(f"  +{time.time()-t:.0f} {r.status} {r.request.resource_type} {r.url.split('?')[0][-70:]} {r.headers.get('content-length')}") if "rd" in r.url.lower() or "crown" in r.url.lower() or r.status>=400 else None)
    pg.on("requestfailed",lambda r: print("  실패",r.failure,r.url.split('?')[0][-80:]))
    pg.on("console",lambda c: print("  콘솔",c.type,c.text[:160]) if c.type in("error","warning") else None)
    pg.on("dialog",lambda d:(print("  알림",d.message[:150]),d.dismiss()))
    org=pg.evaluate
    ST="""()=>{const f=document.getElementById('rdViewFrame'); if(!f) return null; const d=f.contentDocument; return [d.body.innerText.replace(/\\s+/g,' ').slice(0,150), [...d.querySelectorAll('div')].filter(x=>x.offsetWidth>300&&x.offsetHeight>50).length, [...d.scripts].map(s=>s.src.split('/').pop()).filter(Boolean)]}"""
    m.time=type("T",(),{"sleep":staticmethod(lambda s:(pg.wait_for_timeout(int(s*1000)), s==20 and wait_more()))})
    def wait_more():
        for i in range(12):
            r=org(ST)[0]; print(f"  {time.time()-t:.0f}초 보고서:",hide(r)[:60])
            if "Loading" not in r: break
            pg.wait_for_timeout(4000)
    m_exp=lambda *a,**k: (_ for _ in ()).throw(RuntimeError("저장 단추는 안 누름"))
    pg.expect_download=m_exp
    print("화면",pg.evaluate("()=>{try{const w=nexacro.getApplication().mainframe.VFrameSet.FrameSdi.form.divWork_M08010200.form.divWork.form;return [w.dcsnYm,!!w.bplcMngNo]}catch(e){return String(e)}}"))
    def cap(js,*a):
        r=org(js,*a)
        if isinstance(r,dict) and "rdStr" in r: print("  보고서 자료 길이",len(r["rdStr"]),r["rdName"])
        if isinstance(r,str) and "<html" in r[:600].lower(): print("  html 길이",len(r),hide(re.sub(r"\s+"," ",re.sub(r"<[^>]+>"," ",r)))[:150])
        return r
    pg.evaluate=cap
    print("표",org("""()=>{const o=[],seen=new Set(); const w=nexacro.getApplication().mainframe.VFrameSet.FrameSdi.form.divWork_M08010200.form;
      const go=(f,p,d)=>{ if(!f||d>7||seen.has(f)) return; seen.add(f); for(const k in f){ let v; try{v=f[k]}catch(e){continue} if(!v||typeof v!=='object') continue;
        if(v._type_name==='Dataset'){ if(v.rowcount) o.push([p+k,v.rowcount,[...Array(v.getColCount()).keys()].map(i=>v.getColID(i)).slice(0,40).join(',')]); }
        else if(v.form) go(v.form,p+k+'.',d+1); else if(v._type_name==='Tabpage'||v._type_name==='Div'||v._type_name==='Tab') go(v,p+k+'.',d+1); } }; go(w,'',0); return o; }"""))
    print(m.print_and_save_pdf(pg,ctx,"_시험","202612"))
