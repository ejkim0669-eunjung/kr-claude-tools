import sys,os
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
out=sys.argv[1]
assert not os.path.exists(out),'같은 이름 파일이 있음'
wb=Workbook(); a=wb.active; a.title='예상세액 비교'; b=wb.create_sheet('절세방안')
H=PatternFill('solid',fgColor='1F3864'); Y=PatternFill('solid',fgColor='FFF2CC'); G=PatternFill('solid',fgColor='E2EFDA')
T=Side(style='thin',color='BFBFBF'); BD=Border(left=T,right=T,top=T,bottom=T); W=Alignment(wrap_text=True,vertical='center')
a['A1']='아리씨엠 2026년 귀속 예상 법인세·지방소득세'; a['A1'].font=Font(bold=True,size=14)
a['A2']='노란 칸을 바꾸면 전체가 다시 계산됩니다. 세무조정 전 추정치입니다. (단위: 원)'
inp=[('법인세차감전이익 (손익 PDF 2쪽)',869957072),('세무조정 가산(+)·차감(-)',0),('이월결손금 (2025년 세무조정계산서: 없음)',0),
('이월 연구인력개발비 공제 (2025년 별지 제8호 부표3)',6637572),('2026년 연구원급여, 국고보조분 제외 (손익 PDF)',33050000),('2026년 내일채움공제 (2025년에도 인력개발비로 공제)',2640000)]
for i,(k,v) in enumerate(inp,4):
    a.cell(i,1,k); c=a.cell(i,2,v); c.fill=Y
a['A10']='과세표준'; a['B10']='=B4+B5-B6'
hd=['구분','① 아무 감면 없음','② 중소기업특별감면 20%','③ 창업중소기업감면 50%']
for j,h in enumerate(hd,1):
    c=a.cell(12,j,h); c.fill=H; c.font=Font(bold=True,color='FFFFFF'); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
rows=[('감면율',['0','0.2','0.5']),
('법인세 산출세액 (2억 이하 10%, 초과 20%)',['=IF($B$10<=200000000,$B$10*10%,20000000+($B$10-200000000)*20%)']*3),
('최저한세 (중소기업 7%)',['=$B$10*7%']*3),
('감면세액',['=ROUNDDOWN(MIN({c}14*{c}13,MAX({c}14-{c}15,0){lim}),0)']*3),
('연구인력개발비 공제 (이월분 + 당기 25%)',['0']+['=MIN($B$7+($B$8+$B$9)*25%,{c}14-{c}16)']*2),
('① 납부할 법인세',['={c}14-{c}16-{c}17']*3),
('② 법인지방소득세 (감면 없음)',['=IF($B$10<=200000000,$B$10*1%,2000000+($B$10-200000000)*2%)']*3),
('합계 (①+②)',['={c}18+{c}19']*3),
('감면 없음 대비 절감액',['=$B$20-{c}20']*3)]
for i,(k,fs) in enumerate(rows,13):
    a.cell(i,1,k)
    for j,f in enumerate(fs,2):
        c='ABCD'[j-1]; lim={2:'',3:',100000000',4:',500000000'}[j]
        a.cell(i,j,float(f) if not f.startswith('=') else f.format(c=c,lim=lim))
    if i==13:
        for j in(2,3,4): a.cell(i,j).number_format='0%'
for r in range(4,22):
    for j in range(1,5):
        c=a.cell(r,j)
        if c.value is not None:
            c.border=BD
            if j>1 and r not in(12,13): c.number_format='#,##0'
for r in(18,20,21):
    for j in range(1,5): a.cell(r,j).font=Font(bold=True)
for r in range(13,22): a.cell(r,4).fill=G
notes=['②의 감면한도는 1억원입니다. 직원이 줄면 1명당 500만원씩 한도가 줄어들지만, 계산된 감면액이 한도보다 훨씬 적습니다.',
'③은 이익 전부가 감면사업 소득이라고 본 값입니다. 이자수익 등 사업과 무관한 소득은 신고 때 빼야 합니다.',
'지방소득세는 법인세 감면·공제가 적용되지 않아 ①②③ 모두 같습니다. 이익 자체를 줄여야만 함께 줄어듭니다.',
'통합고용세액공제 이월액 34,957,826원은 넣지 않았습니다. 2026년 직원 감소에 따른 추징, 창업감면과의 중복 여부를 먼저 확인해야 합니다.',
'원천납부세액, 가산세, 손금불산입(과태료 등)은 반영하지 않았습니다.']
for i,n in enumerate(notes,23):
    a.merge_cells(start_row=i,start_column=1,end_row=i,end_column=4); a.cell(i,1,'※ '+n).alignment=W; a.row_dimensions[i].height=32
a.column_dimensions['A'].width=50
for x in 'BCD': a.column_dimensions[x].width=22
a.row_dimensions[12].height=30
b['A1']='절세방안 (효과가 큰 순서)'; b['A1'].font=Font(bold=True,size=14)
R=[('순위','방안','쉽게 말하면','근거','언제까지','확인할 것'),
(1,'창업중소기업 세액감면 50%','과밀억제권역 밖에서 창업한 회사는 이익이 난 해부터 5년간 법인세 절반을 깎아 줍니다.','조특법 제6조 ①항 1호 가목 2), ③항 10호','2027-03-31 신고 때 감면신청서 제출','기존 사업의 승계·확장이 아닌 새 창업인지(제6조 ⑩항), 실제 업무가 전문·과학·기술 서비스업인지, 과밀억제권역에 지점이 없는지'),
(2,'연구인력개발비 세액공제 25%','연구원 인건비의 25%를 세금에서 뺍니다. 최저한세에 걸리지 않고 창업감면과 함께 받습니다.','조특법 제10조 ①항 3호, 제144조','신고 때','연구전담부서 인정 유지, 연구원이 연구만 전담하는지, 국고보조금 받은 인건비는 제외'),
(3,'매출 귀속시기 점검','12월 31일까지 끝난 만큼만 올해 매출입니다. 1년 미만 계약은 용역을 끝낸 해에 잡을 수 있습니다.','법인세법 시행령 제69조','결산 전','계약서별 기간·진행률·완료일. 계산서 발행일로 정하는 것이 아니며, 임의로 미루면 안 됩니다'),
(4,'퇴직연금 납입','대표와 직원의 퇴직금을 미리 연금에 넣으면 비용이 됩니다. 대표 추계액은 정관 기준 44,643,440원입니다.','법인세법 시행령 제44조의2, 제44조 ④⑤항','2026-12-31까지 실제 입금','대표가 규약상 가입 대상인지, 이미 낸 금액은 한도에서 차감'),
(5,'빠진 비용 채우기','올해 받은 용역인데 아직 비용에 안 넣은 외주비, 12월 카드값, 4대보험, 감가상각비를 넣습니다.','법인세법 제19조, 제40조','결산 전','전기에서 넘어온 선급비용 102,414,520원이 12월 비용으로 옮겨졌는지, 올해 비용이 맞는지'),
(6,'2027년 대표 급여 조정','내년에도 이익이 크면 연초에 급여와 상여 기준을 주주총회에서 정해 둡니다.','법인세법 시행령 제43조','2027년 초','대표 개인의 소득세와 4대보험이 늘어나므로 함께 계산. 기준 없이 준 연말 상여는 비용 불인정')]
for i,r in enumerate(R,3):
    for j,v in enumerate(r,1):
        c=b.cell(i,j,v); c.alignment=W; c.border=BD
        if i==3: c.fill=H; c.font=Font(bold=True,color='FFFFFF')
    b.row_dimensions[i].height=24 if i==3 else 82
b['A11']='납부 일정'; b['A11'].font=Font(bold=True)
for i,t in enumerate(['법인세: 2027-03-31 신고·납부. 납부세액이 1천만원을 넘으면 중소기업은 2개월 안에 나누어 낼 수 있습니다.','법인지방소득세: 2027-04-30 신고·납부.','이익 1,000만원을 줄일 때 줄어드는 세금: 감면이 없으면 220만원, 창업감면 50%를 받으면 120만원입니다.'],12): b.cell(i,1,t)
for x,w in zip('ABCDEF',(6,24,44,30,22,44)): b.column_dimensions[x].width=w
for s in(a,b):
    s.page_setup.orientation='landscape'; s.page_setup.paperSize=9; s.page_setup.fitToWidth=1; s.page_setup.fitToHeight=1; s.sheet_properties.pageSetUpPr.fitToPage=True
wb.save(out)
