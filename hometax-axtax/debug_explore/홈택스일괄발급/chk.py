import sys,os
sys.path.insert(0,r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as c, openpyxl
S=os.path.dirname(os.path.abspath(__file__))
d=os.path.join(S,"form.xlsx")
if os.path.exists(d): os.remove(d)
c.excel_batch([(r"C:\Users\admin\Desktop\1. 김은정 거래처\세금계산서 양식-수정.xls",d,51)])
wb=openpyxl.load_workbook(d,data_only=True)
print([(w.title,w.sheet_state,w.max_row) for w in wb][:12], "active",wb.active.title)
def m(v):
    if isinstance(v,(int,float)) and abs(v)>=1000: return f"<{len(str(int(abs(v))))}자리>"
    return v
w=wb.worksheets[0]
for r in range(1,7): print(r,[(x.coordinate,str(m(x.value))[:60]) for x in w[r] if x.value is not None])
rows=[r for r in range(7,w.max_row+1) if any(x.value is not None for x in w[r])]
print("데이터 줄",len(rows),rows[:1],rows[-1:])
for r in rows[:1]: print([(x.coordinate, type(x.value).__name__, "값" ) for x in w[r] if x.value is not None])
