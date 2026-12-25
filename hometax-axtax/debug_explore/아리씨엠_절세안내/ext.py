import sys,re,pdfplumber
sys.stdout.reconfigure(encoding='utf-8')
with pdfplumber.open(sys.argv[1]) as p:
    for i,pg in enumerate(p.pages):
        t=pg.extract_text(layout=False) or ''
        t=re.sub(r'\d{6}-\d{7}|\d{3}-\d{2}-\d{5}|\d{6}-\d{2}-\d{6}','[번호]',t)
        t=re.sub(r'(주식회사|\(주\))?\s*아리씨엠(\(RECM Corp\.?\))?','[회사]',t)
        t=re.sub(r'((?:성\s*명|대표자?|주\s*소)\s*[:：]?\s*)\S.*',r'\1[가림]',t)
        print(f'--- p{i+1} 글자수 {len(t)} 이미지 {len(pg.images)}'); print(t)
