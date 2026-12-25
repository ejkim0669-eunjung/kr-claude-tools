import sys,os
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
out=sys.argv[1]; assert not os.path.exists(out)
p=869957072; s=int(2e7+(p-2e8)*.2); l=int(2e6+(p-2e8)*.02); rd=6637572+int((33050000+2640000)*.25)
def col(r,rdv):
    g=int(s*r); n=s-g-rdv; assert s-g>=p*.07
    return [s,-g,-rdv,n,l,n+l,s+l-n-l]
C=[col(0,0),col(.2,rd),col(.5,rd)]
wb=Workbook(); w=wb.active; w.title='절세 안내'
F='맑은 고딕'; N='1F3864'; T=Side(style='thin',color='BFBFBF'); BD=Border(left=T,right=T,top=T,bottom=T)
for x,k in zip('ABCD',(27,24,24,24)): w.column_dimensions[x].width=k
r=1
def line(t,h=18,size=10,bold=False,color='000000',fill=None):
    global r
    w.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4); c=w.cell(r,1,t)
    c.font=Font(name=F,size=size,bold=bold,color=color); c.alignment=Alignment(wrap_text=True,vertical='center')
    if fill:
        for j in range(1,5): w.cell(r,j).fill=PatternFill('solid',fgColor=fill)
    w.row_dimensions[r].height=h; r+=1
def head(t): line(t,22,11,True,N)
def row(v,h=17,hd=False,bold=False,span=False,hi=False):
    global r
    if span: w.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4)
    for j in range(1,5):
        c=w.cell(r,j); c.border=BD
        if j<=len(v): c.value=v[j-1]
        c.font=Font(name=F,size=10,bold=hd or bold or (span and j==1),color='FFFFFF' if hd else '000000')
        num=isinstance(c.value,int); c.number_format='#,##0'
        c.alignment=Alignment(wrap_text=True,vertical='center',horizontal='right' if num else 'center' if hd else 'left')
        if hd: c.fill=PatternFill('solid',fgColor=N)
        elif hi and j==4: c.fill=PatternFill('solid',fgColor='E2EFDA')
    w.row_dimensions[r].height=h; r+=1
line('2026년 귀속 법인세 예상세액 및 절세 안내',30,16,True,N)
line('주식회사 아리씨엠 귀중  |  2026년 12월 24일  |  2026년 손익계산서 기준 추정',18,9,color='595959')
line(f'올해 세전이익은 {p:,}원입니다. 요건 확인 후 창업중소기업 감면과 연구인력개발비 공제를 적용하면 세금이 약 {C[2][6]/(s+l):.0%} 줄어들 것으로 예상됩니다.',34,11,True,fill='DDEBF7')
head('1. 예상 세금 (단위: 원)')
row(['구분','감면 없음','중소기업특별감면 20%','창업중소기업감면 50%'],20,hd=True)
for i,k in enumerate(['법인세 산출세액','감면세액','연구인력개발비 공제','납부할 법인세','법인지방소득세','합계','줄어드는 세금']):
    row([k]+[c[i] for c in C],bold=i in(3,5,6),hi=True)
line('두 감면은 하나만 적용할 수 있습니다. 지방소득세에는 법인세 감면이 적용되지 않습니다.',17,9,color='595959')
head('2. 절세 방안')
for k,t in [('창업중소기업 감면',' 수도권 과밀억제권역 밖에서 새로 창업한 회사는 5년간 법인세의 50%를 감면받을 수 있습니다. (조세특례제한법 제6조)'),
('연구인력개발비 공제','연구전담 인력 인건비의 25%를 세금에서 뺍니다. 국고보조금으로 지급한 인건비는 제외합니다. (조세특례제한법 제10조)'),
('퇴직연금 납입','12월 31일까지 실제 입금한 금액을 한도 안에서 올해 비용으로 처리합니다. (법인세법 시행령 제44조의2)'),
('매출 시기 확인','용역의 진행률이나 완료일에 맞는 금액만 올해 매출로 잡습니다. (법인세법 시행령 제69조)'),
('누락 비용 반영','올해 제공받은 외주용역비와 12월 카드 사용분 중 빠진 비용을 반영합니다.')]: row([k,t.strip()],32,span=True)
head('3. 보내 주실 자료')
for k,t in [('12월 31일까지','퇴직연금 추가 납입 여부와 금액 (납입 전에 먼저 연락 부탁드립니다)'),
('결산 전까지','① 2026년 용역계약서와 용역별 진행률·완료일\n② 외주용역비·지급수수료의 계약서와 세금계산서, 아직 받지 못한 청구서\n③ 설립 때 다른 사업체의 사업이나 자산을 넘겨받았는지 여부, 다른 지점·사업장 유무\n④ 연구전담부서 인정서, 연구원의 담당 업무와 변동 내역')]: row([k,t],20 if '\n' not in t else 64,span=True)
head('4. 신고·납부 일정')
row(['법인세','2027년 3월 31일까지 (납부세액 1,000만원 초과 시 2개월 이내 분납 가능)'],19,span=True)
row(['법인지방소득세','2027년 4월 30일까지 (납부세액 100만원 초과 시 2개월 이내 분납 가능)'],19,span=True)
line('이 안내는 세무조정 전 추정입니다. 감면 요건 검토와 결산 결과에 따라 실제 세액이 달라질 수 있습니다.',22,9,color='595959')
w.print_area=f'A1:D{r-1}'; w.page_setup.paperSize=9; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=1; w.sheet_properties.pageSetUpPr.fitToPage=True
w.print_options.horizontalCentered=True; w.sheet_view.showGridLines=False
for m in('left','right','top','bottom'): setattr(w.page_margins,m,.5)
wb.save(out)

