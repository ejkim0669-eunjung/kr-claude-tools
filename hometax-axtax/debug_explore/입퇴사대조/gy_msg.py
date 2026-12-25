"""고용산재 '부과고지 보험료 조회'에서 관리번호별 안내문 읽기(조회만). 사용: gy_msg.py 줄번호,..  (추가명단.xlsx 순서)"""
import sys,re,openpyxl; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
rows=list(openpyxl.load_workbook("debug_explore/입퇴사대조/추가명단.xlsx").active.iter_rows(min_row=2,values_only=True))
with sync_playwright() as p:
    b=p.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=30000)
    pg=next(x for x in b.contexts[0].pages if "comwel" in x.url); dl=[]
    def on(d):
        dl.append(d.message)
        try: d.dismiss()
        except Exception: pass          # 같은 크롬에 붙은 다른 세션이 먼저 닫음
    pg.on("dialog",on)
    VIS="""()=>[...document.querySelectorAll('.w2window,.w2popup_window')].filter(w=>w.offsetWidth>0).map(w=>[w.id,w.innerText.slice(0,250)])"""
    print("시작 때 떠 있는 창",[x[0] for x in pg.evaluate(VIS)])
    for k in map(int,sys.argv[1].split(",")):
        no,_,biz=rows[k-1][:3]; g=re.sub(r"(\d{3})(\d\d)(\d{5})(\d)",r"\1-\2-\3-\4",re.sub(r"\D","",str(biz))+"0"); dl.clear()
        pg.evaluate("""g=>{const c=i=>$w.getComponentById('mf_wfm_content_'+i); try{c('edtSaeopjangNm').setValue('')}catch(e){}
            c('maeGwanriNo').setValue(g); c('comYear').setValue('2026'); c('comMM').setValue('12'); document.getElementById('mf_wfm_content_btnSearch').click()}""",g)
        for _ in range(12):
            pg.wait_for_timeout(1000)
            nm=pg.evaluate("()=>(document.getElementById('mf_wfm_content_edtSaeopjangNm')||{}).value||''"); w=pg.evaluate(VIS)
            if nm or w or dl: break
        print(no,"사업장명","나옴" if nm else "없음","| 알림",dl,"| 창",[re.sub(r"\s+"," ",x[1]) for x in w])
        for x in w:
            c=pg.locator(f"[id='{x[0]}_close']"); 
            if c.count() and c.is_visible(): c.click()
        pg.wait_for_timeout(2500)
