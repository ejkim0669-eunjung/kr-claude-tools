import openpyxl,glob,sys,os
sys.stdout.reconfigure(encoding="utf-8")
for f in glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)),"*내려받기.xlsx")):
    ws=openpyxl.load_workbook(f).active; print(os.path.basename(f),ws.dimensions)
    print([(k,ws.cell(1,k).value,ws.cell(2,k).value) for k in range(1,ws.max_column+1)])
    for r in range(3,ws.max_row+1): print(ws.cell(r,1).value,ws.cell(r,2).value,[ws.cell(2,k).value or ws.cell(1,k).value for k in range(3,ws.max_column+1) if ws.cell(r,k).value])
