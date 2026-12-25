import sys,json
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
no=int(sys.argv[1]); g=json.load(open(rf'C:\hometax-axtax\debug_explore\장부점검\자료\{no:03d}.json',encoding='utf-8'))['gl']
r=[r for r in g if X.debit(r) and str(r['no_exter2']) in('88','89') and str(r['yn_card'])=='0' and str(r['nm_cardgb'])=='1' and not X.re.search('접대|원장|이사',r['nm_acctit']) and str(r['cd_acctit'])[0] in '58'][0]
t=X.targets({no})[0]; md=str(r['da_date'])[4:]; sq=r['sq_acttax2']; print(r['da_date'],r['nm_acctit'],r['nm_trade'],r['no_exter2'])
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP).contexts[0]; cmo=X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1])
    with X.lock(): sa=cmo.__enter__()
    try:
        X.shut(sa); X.slip_screen(sa); g=X.W.show_period(sa,md,md); sa.set_default_timeout(4000)
        bl=[]
        sa.route('**/*',lambda q: q.continue_() if q.request.method in('GET','OPTIONS','HEAD') else (bl.append((q.request.method,q.request.url.split('?')[0][-50:],q.request.post_data)),q.abort()))
        i=[i for i,x in enumerate(g) if x.get('sq_acttax2')==sq][0]
        sa.evaluate(f"()=>{{const g=Grids.getActiveGrid();g.setCurrent({{dataRow:{i},column:'gj_gubun'}})}}"); sa.wait_for_timeout(1200)
        xy=sa.evaluate(X.CELL,i); sa.locator('#sabk0102GridTop').click(position={'x':xy[0],'y':xy[1]}); sa.wait_for_timeout(1200)
        S=sa.locator("div[class*=LS_ngh_select2]:visible"); print('칸',[(e.inner_text()[:30],e.locator('input').first.get_attribute('id')) for e in S.all()])
        f=sa.locator('#yn_card').locator("xpath=ancestor::div[contains(@class,'LS_ngh_select2')]").locator('.fakeinput')
        f.click(); sa.wait_for_timeout(700); sa.screenshot(path=r'C:\hometax-axtax\debug_explore\제출제외\카드1.png')
        print('목록',sa.evaluate("()=>[...document.querySelectorAll('li,a,span')].filter(e=>e.offsetParent&&/^\\s*\\d\\. ?\\S/.test(e.textContent)&&e.textContent.length<25).map(e=>e.textContent.trim())"))
        sa.keyboard.type('1' if str(r['no_exter2'])=='88' else '2'); sa.wait_for_timeout(400); sa.keyboard.press('Enter'); sa.wait_for_timeout(2000)
        sa.screenshot(path=r'C:\hometax-axtax\debug_explore\제출제외\카드2.png')
        print('창',[d.inner_text()[:300] for d in sa.locator(X.DLG).all()]); print('칸',[e.inner_text()[:30] for e in S.all()]); print('막음',bl)
    finally: cmo.__exit__(None,None,None)
