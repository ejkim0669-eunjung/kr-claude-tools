"""국민연금 EDI: 사람이 로그인하면(탭 주소가 nexacro/index.html) 로그아웃 원인을 단계별로 기록하고, 살아 있으면 extra_gongdan.py nps 실행.
로그인 화면에는 붙지 않는다 — 크롬 탭 목록(/json)의 주소만 본다. 새로고침은 하지 않는다. 사용: python -I nps_wait.py [YYYY-MM] (최대 40분 기다림)"""
import sys,os,time,json,subprocess,urllib.request
R=r"C:\hometax-axtax"; sys.path.insert(0,R); sys.stdout.reconfigure(encoding="utf-8",line_buffering=True)
ym=sys.argv[1] if len(sys.argv)>1 else "2026-12"
T=time.time(); say=lambda *a: print(f"{time.strftime('%H:%M:%S')}",*a)
on=lambda: any(t["type"]=="page" and "edi.nps.or.kr/nexacro/index.html" in t["url"] for t in json.load(urllib.request.urlopen("http://127.0.0.1:9333/json",timeout=10)))
say("로그인 기다림")
while not on():
    if time.time()-T>2400: say("40분 동안 로그인 없음 — 끝"); sys.exit(2)
    time.sleep(3)
say("로그인 감지"); time.sleep(12)
from playwright.sync_api import sync_playwright
import nps_edi_axtax as m
SDI="() => { try { nexacro.getApplication().mainframe.VFrameSet.FrameSdi.form; return true; } catch(e) { return false; } }"
FR="""() => { const f=nexacro.getApplication().mainframe.VFrameSet.FrameSdi,o=[]; for (const k in f) { try { if (f[k]&&f[k]._type_name==='ChildFrame') o.push([k,String(f[k].formurl)]); } catch(e){} } return o; }"""
DS="""() => { const pf=nexacro.getApplication().mainframe.VFrameSet.FrameSdi.ChangeBusi.form.divPopBg.form.divPopWork.form,o=[]; for (const k in pf) { try { if (pf[k]._type_name==='Dataset') o.push([k,pf[k].rowcount]); } catch(e){} } return o; }"""
ok=False
with sync_playwright() as p:
    b=p.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=30000); pg=m.get_nps(b.contexts[0])
    def dlg(d):
        say("알림창:",d.message[:200])
        try: d.dismiss()
        except Exception: pass
    pg.on("dialog",dlg)
    pg.on("framenavigated",lambda f: f==pg.main_frame and say("화면 이동:",f.url.split("?")[0]))
    pg.on("response",lambda r: ("logout" in r.url.lower() or "login" in r.url.lower() or r.status>=400) and say("응답",r.status,r.url.split("?")[0][-90:]))
    try:
        for i in range(20):
            if pg.evaluate(SDI): break
            pg.wait_for_timeout(1000)
        say("화면 준비",pg.evaluate(SDI),i,"초 | 떠 있는 창",pg.evaluate(FR))
        pg.wait_for_timeout(5000); say("5초 그대로 둠 — 로그인",on())
        if not pg.evaluate("()=>!!nexacro.getApplication().mainframe.VFrameSet.FrameSdi.ChangeBusi"):
            pg.evaluate("()=>{nexacro.getApplication().mainframe.VFrameSet.FrameSdi.form.divHeader.form.divHeader.form.btnChangeBusi.click()}")
        for _ in range(8):
            pg.wait_for_timeout(1000)
            if pg.evaluate("()=>!!nexacro.getApplication().mainframe.VFrameSet.FrameSdi.ChangeBusi"): break
        pg.wait_for_timeout(3000); say("전환 창 데이터",pg.evaluate(DS),"| 창",pg.evaluate(FR),"| 로그인",on()); ok=on()
    except Exception as e: say("멈춤:",str(e)[:200]); pg.wait_for_timeout(3000)
if not ok: say("로그아웃됨 — 받지 않음"); sys.exit(3)
for part in ("4,5,6,7,10","2","1,3,8,9"):   # 건강보험 수임이 확인된 곳 먼저
    if not on(): say("로그아웃됨 — 멈춤"); sys.exit(3)
    say("받기",part); subprocess.run([sys.executable,"-u","-I",os.path.join(R,"debug_explore","입퇴사대조","extra_gongdan.py"),"nps",ym,part],cwd=R)
say("끝 — 로그인",on())
