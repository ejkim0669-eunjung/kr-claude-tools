"""사회보험 조회명단에 없는 회사의 공단 자료 받기 — 기존 *_list 스크립트를 고치지 않고 명단·저장 폴더 이름만 바꿔 실행.
사용: python -I extra_gongdan.py open | dry | nhis | nps | gy  [YYYY-MM]
저장: 바탕화면\\사회보험추가_YYYY년M월\\<상호>"""
import sys,os,re,json,urllib.request
R=r"C:\hometax-axtax"; sys.path.insert(0,R); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
NOS=(3,4,5,6,14,15,32,69,70,85)          # 김은정 담당거래처 명단 번호(12월 공단 자료 없던 곳)
FILE={"nhis":"nhis_edi_list_axtax.py","nps":"nps_edi_list_axtax.py","gy":"comwel_gy_list_axtax.py"}
LIST=os.path.join(R,"debug_explore","입퇴사대조","추가명단.xlsx")
def make_list():
    import wehago_payroll_check_axtax as pc
    wb=openpyxl.Workbook(); ws=wb.active; ws.append(["일련번호","상호(성명)","사업자등록번호","국민연금","건강보험","고용보험"])
    for i,(no,n,b) in enumerate(pc.load_targets(set(NOS)),1): ws.append([no,n,b]); print(f"줄 {i} = 담당거래처 {no}번")
    assert ws.max_row==len(NOS)+1; wb.save(LIST)
def source(k):
    s=open(os.path.join(R,FILE[k]),encoding="utf-8-sig").read()
    for a,b in (('"사회보험 조회명단.xlsx"',repr(LIST)),('f"사회보험_{','f"사회보험추가_{')):
        assert a in s,(k,a); s=s.replace(a,b)
    if k=="nps":   # 로그인 직후엔 사업장 선택 창(ChangeBusi)이 떠 있고 그 창을 닫으면 로그아웃되는 것으로 보임(2026-12-24) → 그 창이 있으면 아무 창도 안 닫는다
        a="const f=nexacro.getApplication().mainframe.VFrameSet.FrameSdi;\n"; assert s.count(a)==1
        s=s.replace(a,a+"          if (f.ChangeBusi) return;\n")
        a="m.switch_firm = _switch\n"; assert s.count(a)==1
        s=s.replace(a,a+"m.print_tab5_pdf = lambda *x: (None, 0)\n")   # 국고지원 PDF 는 이 점검에 안 씀
    return s
def patch_save():
    """다른 세션이 같은 크롬에 붙었다 떨어지면 받은 파일이 그 세션의 임시 폴더(같은 고유번호)나 '다운로드' 폴더로 간다(2026-12-24) → 그 파일을 가져온다."""
    import glob,shutil,time,base64
    from playwright.sync_api import Download,Page
    # 화면이 만든 파일(blob)을 잡아 둔다 — 임시 폴더가 통째로 사라져도 살릴 수 있게(dohwa_payroll_check 와 같은 방법)
    HOOK='''()=>{ const a=[window]; document.querySelectorAll('iframe').forEach(f=>{try{f.contentWindow.document&&a.push(f.contentWindow)}catch(e){}});
      window.__axBlob=null; for(const w of a){ if(w.__axHook) continue; w.__axHook=1; const o=w.URL.createObjectURL; w.URL.createObjectURL=function(b){ if(b&&b.size) window.__axBlob=b; return o.apply(this,arguments); }; } }'''
    READ='''async()=>{ const b=window.__axBlob; if(!b) return null; const u=new Uint8Array(await b.arrayBuffer()); let s=''; for(let i=0;i<u.length;i+=32768) s+=String.fromCharCode(...u.subarray(i,i+32768)); return btoa(s); }'''
    class Exp:
        """단추를 누른 뒤 내려받기 신호나 화면 blob 중 먼저 오는 것을 60초까지 기다린다. 누른 뒤의 요청 주소를 기록."""
        def __init__(self,pg): self.pg,self.dl=pg,[]
        def __enter__(self):
            pg=self.pg
            # 보고서가 안 떠도 되게 인쇄용 전체 명단(dsRdList2)을 먼저 남긴다 — 가린 주민번호 칸의 앞 6자리만
            r=pg.evaluate('''()=>{const w=nexacro.getApplication().mainframe.VFrameSet.FrameSdi.form.divWork_M08010200.form.divWork.form,t=w.tab00.Tabpage1.form,l=t.dsRdList2,o=[];
              for(let i=0;i<l.rowcount;i++) o.push([String(l.getColumn(i,'jnprNm')),String(l.getColumn(i,'errno')).slice(0,6)]); return {biz:String(w.bplcMngNo).slice(0,10),ym:String(w.dcsnYm),n:Number(t.dsPageInfo2.getColumn(0,'totRowCnt')),rows:o}}''')
            print("  화면 명단",len(r["rows"]),"명 / 총",r["n"])
            if r["n"]==len(r["rows"]):
                J=os.path.join(R,"debug_explore","입퇴사대조","연금화면.json"); d=json.load(open(J,encoding="utf-8")) if os.path.exists(J) else {}
                d[r["ym"]+"_"+r["biz"]]=r["rows"]; json.dump(d,open(J,"w",encoding="utf-8"),ensure_ascii=False)
            for _ in range(30):   # 보고서 서버가 느리면 20초로는 'Loading' 상태라 단추가 안 먹는다(2026-12-24 약 50초 걸림)
                if "Loading" not in pg.evaluate("()=>document.getElementById('rdViewFrame').contentDocument.body.innerText"): break
                pg.wait_for_timeout(2000)
            else: raise TimeoutError("보고서가 60초 안에 안 뜸 — 화면 표로 대신")
            pg.wait_for_timeout(2000); pg.evaluate(HOOK); self.t=time.time(); say=lambda k,u: print(f"    +{time.time()-self.t:.0f}초 {k} {u.split('?')[0][-80:]}")
            self.on=[("download",lambda d:(self.dl.append(d),say("내려받기",d.url))),("response",lambda r:say(f"응답 {r.status}",r.url)),("requestfailed",lambda r:say("요청 실패 "+str(r.failure)[:40],r.url)),
                     ("console",lambda m:m.type=="error" and say("오류",m.text)),("dialog",lambda d:(say("알림창",d.message[:100]),d.dismiss()))]
            for k,fn in self.on: pg.on(k,fn)
            print("  PDF 단추 누름",time.strftime("%H:%M:%S")); return self
        def __exit__(self,*e):
            if e[0]: return
            for _ in range(60):
                self.pg.wait_for_timeout(1000)
                if self.dl or self.pg.evaluate("()=>!!window.__axBlob"): break
            for k,fn in self.on: self.pg.remove_listener(k,fn)
            if not self.dl and not self.pg.evaluate("()=>!!window.__axBlob"): print("  60초 동안 PDF 없음"); raise TimeoutError
        @property
        def value(self): return self.dl[0] if self.dl else self
        def save_as(self,path): open(path,"wb").write(base64.b64decode(self.pg.evaluate(READ))); print("  (화면 blob 으로 저장)")
    def expect(self,*a,**k): return Exp(self)
    Page.expect_download=expect
    org=Download.save_as
    def save_as(self,path):
        try: return org(self,path)
        except Exception as e:
            print("  저장 오류",str(e)[:90])
            if "ENOENT" not in str(e): raise
            g=re.search(r"artifacts-\w+[\\/]([0-9a-f-]{36})",str(e)).group(1)
            t=glob.glob(os.path.join(os.environ["TEMP"],"playwright-artifacts-*",g))
            if len(t)==1: shutil.copyfile(t[0],path); print("  (다른 임시 폴더에서 복사)"); return
            stem,ext=os.path.splitext(self.suggested_filename)
            c=[x for x in glob.glob(os.path.join(os.path.expanduser("~"),"Downloads",glob.escape(stem)+"*"+ext)) if time.time()-os.path.getmtime(x)<90]
            if len(c)!=1:
                x=self.page.evaluate(READ); print("  (내려받기 폴더에 없음 — 화면 blob",("있음)" if x else "없음)"))
                if not x: raise
                open(path,"wb").write(base64.b64decode(x)); return
            shutil.move(c[0],path); print("  (다운로드 폴더에서 옮김)")
    Download.save_as=save_as
def main():
    k=sys.argv[1]; ym=sys.argv[2] if len(sys.argv)>2 else "2026-12"
    make_list()
    if k=="open":
        import social_insurance_list_axtax as si
        for n in si.SITES: print(si.LABEL[n],si.site_ready(n))
    elif k=="dry":
        for x in FILE: compile(source(x),x,"exec")
        g={"__name__":"t","__file__":os.path.join(R,FILE["nhis"])}; exec(source("nhis"),g)
        for i,n,f,w in g["load_targets"](set(),True): print("건강 줄",i,"가능" if f else w)
    else:
        patch_save(); sys.argv=[FILE[k],ym]+sys.argv[3:]; p=os.path.join(R,FILE[k])
        exec(compile(source(k),p,"exec"),{"__name__":"__main__","__file__":p})
main()
