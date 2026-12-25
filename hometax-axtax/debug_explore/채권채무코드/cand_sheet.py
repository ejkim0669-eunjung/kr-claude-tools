# 읽기만: 바탕화면 거래처코드_빈줄 엑셀 '남은 줄' 중 후보 있는 줄 → 고르기용 엑셀
import openpyxl, os, collections
from openpyxl.styles import Font, PatternFill, Alignment
D=os.path.join(os.path.expanduser("~"),"Desktop"); src=os.path.join(D,"거래처코드_빈줄_20261001부터_20261224.xlsx")
R=list(openpyxl.load_workbook(src)["남은 줄"].iter_rows(values_only=True)); H=R[0]; ix=H.index("후보(넣지 않음)")
rows=[r for r in R[1:] if r[ix]]
def op(r):
    no,j,why=str(r[0]),r[H.index("판정")],r[H.index("근거")]
    if no=="71" and why=="눈으로 보고 뺌": return "3 보류","12/17 되돌리라고 하신 사람"
    if no=="71": return "3 보류","같은 적요를 '사업소득' 거래처로 처리한 전례만 있음 — 사람별 코드로 할지 정해야 함"
    if j=="후보여럿": return "1 유력","같은 회사로 보이는 코드가 둘 — 장부에는 0000000165 를 주로 씀"
    if j=="일반적요": return "1 유력","같은 적요 줄(11/17)에 이 이름이 적혀 있음 — 같은 사람인지만 확인"
    if no=="17": return "2 확인","받은 사람이 후보, 원래 거래처일 수도 있음"
    return "4 약함","금액만 우연히 같을 수 있음 — 적요와 후보 이름이 다름"
rows=sorted(([*op(r)[:1],*r[:ix+1],op(r)[1]] for r in rows),key=lambda x:x[0])
wb=openpyxl.Workbook(); ws=wb.active; ws.title="후보 있는 줄"
ws.append(["넣기(O)","의견",*H[:ix+1],"설명"])
for r in rows: ws.append([None,*r])
for c in ws[1]:
    c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="DDEBF7")
    ws.column_dimensions[c.column_letter].width={"넣기(O)":9,"의견":9,"상호":24,"적요":34,"금액":14,"근거":36,"후보(넣지 않음)":44,"설명":56,"날짜":11,"판정":10}.get(c.value,9)
    if c.value=="금액":
        for x in ws[c.column_letter][1:]: x.number_format="#,##0"
ws.freeze_panes="C2"; ws.auto_filter.ref=ws.dimensions
out=os.path.join(D,"거래처코드_후보고르기_20261224.xlsx"); wb.save(out)
c=openpyxl.load_workbook(out).active; assert c.max_row-1==len(rows)==40
print(out,len(rows),collections.Counter((r[0],str(r[1])) for r in rows))
