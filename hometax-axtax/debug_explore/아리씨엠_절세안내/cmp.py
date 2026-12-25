import sys,openpyxl
sys.stdout.reconfigure(encoding='utf-8')
a,b=[openpyxl.load_workbook(p) for p in sys.argv[1:]]
print('시트 같음',a.sheetnames==b.sheetnames)
for s in a.sheetnames:
    A,B=a[s],b[s]
    for r in range(1,max(A.max_row,B.max_row)+1):
        for c in range(1,max(A.max_column,B.max_column)+1):
            x,y=A.cell(r,c),B.cell(r,c)
            if x.value!=y.value: print('값 차이',x.coordinate)
            if x.number_format!=y.number_format or x.fill.fgColor.rgb!=y.fill.fgColor.rgb: print('서식 차이',x.coordinate)
