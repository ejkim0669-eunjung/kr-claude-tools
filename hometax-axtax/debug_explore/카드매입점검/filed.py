# 읽기만: 2026 2기 예정 부가세 접수내역 엑셀 ↔ 명단 사업자번호 → 신고회사.json
import sys,glob,os,re,json,collections,openpyxl
sys.path.insert(0,r"C:\hometax-axtax")
import axtax_common as C, wehago_autoslip_send_axtax as A
sys.stdout.reconfigure(encoding="utf-8")
H=os.path.dirname(os.path.abspath(__file__))
src=glob.glob(r"C:\Users\admin\Desktop\1. 김은정 거래처\3.부가세\2026년 부가세  2기 예정\*접수내역*.xls")[0]
dst=os.path.join(H,"접수내역.xlsx")
if not os.path.exists(dst): C.excel_batch([(src,dst,51)])
wb=openpyxl.load_workbook(dst,data_only=True)
lst={b:(i,k,n) for i,k,n,b in A.load_targets(set())}
found={}
for ws in wb:
    rows=list(ws.iter_rows(values_only=True)); print("시트",ws.title,len(rows))
    for r in rows[:6]: print([re.sub(r"\d(?=\d{3})","*",str(c))[:16] for c in r if c is not None])
    for r in rows:
        for c in r:
            b=re.sub(r"\D","",str(c or ""))
            if len(b)==10 and b in lst: found.setdefault(b,[]).append(ws.title)
print("명단",len(lst),"접수됨",len(found),collections.Counter(lst[b][1] for b in found))
json.dump(sorted(lst[b][0] for b in found),open(os.path.join(H,"신고회사.json"),"w"))
print("접수된 번호",sorted(lst[b][0] for b in found))
print("접수 안 된 법인",sorted((v[0],v[2]) for b,v in lst.items() if b not in found and v[1]=="법인"))
# 접수내역은 10/19 조회분 → 같은 폴더 '전체분류' 의 신고대상 두 시트(신고의무 '여')도 보호에 합침
wb=openpyxl.load_workbook(glob.glob(os.path.join(os.path.dirname(src),"*전체분류.xlsx"))[0],data_only=True,read_only=True)
duty=set()
for t in ("김은정 신고대상","신고대상"):
    for r in wb[t].iter_rows(values_only=True):
        duty|={b for c in r if (b:=re.sub(r"\D","",str(c or ""))) in lst and len(b)==10}
prot=set(found)|duty
print("신고대상에만 있음(접수내역에 없음)",sorted((lst[b][0],lst[b][2]) for b in duty-set(found)))
print("접수만 있음",sorted((lst[b][0],lst[b][2]) for b in set(found)-duty))
json.dump(sorted(lst[b][0] for b in prot),open(os.path.join(H,"신고회사.json"),"w")); print("보호",len(prot),sorted(lst[b][0] for b in prot))
