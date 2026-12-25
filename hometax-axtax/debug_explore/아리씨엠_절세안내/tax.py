import sys,re,pdfplumber
sys.stdout.reconfigure(encoding='utf-8')
kw=re.compile(r'이월결손금|창업|특별세액감면|세액공제조정|통합고용|연구.?인력|최저한세|산출세액|과세표준|각사업연도|손금불산입|상시근로자|주업종|업종코드|감면분|농어촌|유보|소기업|중소기업')
with pdfplumber.open(sys.argv[1]) as p:
    print('pages',len(p.pages))
    for i,pg in enumerate(p.pages):
        t=pg.extract_text() or ''
        L=t.split('\n')
        print(f'--p{i+1} {len(t)} |',re.sub(r'\d{3}-\d{2}-\d{5}|\d{6}-\d{7}','[번호]',' '.join(L[:3]))[:110])
        for l in L:
            if kw.search(l) and re.search(r'\d',l): print('   ',re.sub(r'\d{6}-\d{7}','[번호]',l)[:170])
