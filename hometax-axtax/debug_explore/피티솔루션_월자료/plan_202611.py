import json,sys,openpyxl
from openpyxl.styles import Font,PatternFill,Alignment
sys.stdout.reconfigure(encoding="utf-8")
S,out=sys.argv[1:]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="입력표"
ws.append(["전표","일자","구분","계정코드","계정과목","금액","적요","거래처코드","거래처","근거"])
for i,(d,t,g) in enumerate([("2026-11-12","이미향 부친상","별세 11/11 — 현금 인출일 11/12로"),("2026-11-14","유봉현 부친상","발인일(별세일 안 보임)"),("2026-11-15","박성운 축의","예식일"),("2026-11-20","강영주 빙모상","별세일"),("2026-11-21","박종철 조모상","발인일(별세일 안 보임)")],1):
    ws.append([i,d,"차변","81300","접대비(기업업무추진비)",200000,"거래처 경조사비 지급(조정)",None,t,g])
    ws.append([i,d,"대변","10100","현금",200000,"거래처 경조사비 지급(조정)",None,None,"11/12 현금 인출 100만원"])
F=wb.create_sheet("고칠표"); F.append(["일자","전표","지금 계정","지금 거래처","지금 금액","바꿀 내용","근거","구분"])
R={}
for r in json.load(open(S+"/slip_1101.json",encoding="utf-8")):
    if r.get("da_date"): R.setdefault((str(r["da_date"])[4:],int(r["no_acct"])),[]).append(r)
def f(d,no,ac,am,new,why,kind):
    x=[r for r in R[(d,no)] if r["cd_acctit"]==ac and int(r["mn_bungae1"] or r["mn_bungae2"] or 0)==am]
    assert len(x)==1,(d,no,ac,len(x)); r=x[0]
    F.append([d[:2]+"/"+d[2:],no,ac+" "+r["nm_acctit"].strip(),(r["nm_trade"] or "").strip(),am,new,why,kind])
assert 981916-137460-13740==830716 and 2948082-412730-41270==2494082 and 9000+51858==60858
f("1130",11,"25300",1485000,"25100 외상매입금 / (주)도화구조(134)","11/24 매입 세금계산서 분개 대변이 외상매입금","계정")
f("1130",24,"25300",60858,"61200 여비교통비 9,000(주차) + 62200 차량유지비 51,858(LPG)","영수증 2장 합 = 출금액, 7/31 같은 처리","계정")
f("1130",25,"25300",45000,"61200 여비교통비 45,000(주차 15,000×3)","영수증 3장 합 = 출금액, 7/31 같은 처리","계정")
f("1109",1,"13100",500000,"81100 복리후생비 / 거래처 '박광옥 빙모상'","회신 '본인 빙모상', 10월 곽은미·강효원 부의금 같은 처리","계정")
f("1204",2,"13100",10000000,"13400 가지급금 / 박광옥(943)","회신 '가지급금, 내년 3~4월 회수 예정'","계정")
f("1102",3,"90100",830716,"이자수익 981,916 + 차변 선납세금 137,460(선납 법인세 1923)·13,740(선납 지방세 1924)","산업은행 원천징수내역, 9/21 같은 처리","이자")
f("1102",3,"10500",400000000,"거래처 → 산업은행 정기예금 7766-704(3103)","산업은행 예금 만기(10/1 가입분)인데 국민예금으로 걸림","이자")
f("1112",1,"10500",402494082,"정기예금 400,000,000 국민예금 144699701(3730) + 이자수익 2,948,082 + 차변 선납세금 412,730(1923)·41,270(1924)","국민은행 원천징수내역, 실수령액 일치. 지금은 이자까지 정기예금(우리은행)으로 빠져 있음","이자")
for d,no,am,p in(("1105",1,1276270,"26.11.9-28.5.9"),("1112",2,16080,"26.10.26-27.3.31"),("1124",1,24520,"26.12.1-36.11.30"),("1117",3,462600,"26.11.18-27.11.18 (거래처 현대해상)")):
    f(d,no,"62100",am,"적요 → "+p,"증권·영수증 보험기간, 1~10월 적요 방식","적요")
M=json.load(open(S+"/mm.json",encoding="utf-8")); B=json.load(open(S+"/bungae_피티솔루션_2026.json",encoding="utf-8"))
E=wb.create_sheet("야유회 카드(확인)"); E.append(["일자","전표","거래처","합계","지금 비용계정","의견"])
for s in M:
    b=B.get(str(s["sq_acttax1"]))
    if b and str(s["da_date"])[4:] in("1023","1024"):
        a=[l[0] for l in b[1] if l[0] not in("13500","26200")]
        if a!=["81100"]: E.append([str(s["da_date"])[4:],s["no_acct"],s["nm_trade"],int(s["mn_sum"]),a[0],"다른 야유회 건은 81100 복리후생비 — 맞출지 확인"])
for w in wb:
    for c in w[1]: c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="DDEBF7")
    for col in w.columns: w.column_dimensions[col[0].column_letter].width=min(60,max(sum(2 if ord(k)>127 else 1 for k in str(c.value or "")) for c in col)+2)
    for row in w.iter_rows(min_row=2):
        for c in row:
            c.alignment=Alignment(wrap_text=True,vertical="center")
            if isinstance(c.value,int) and c.value>9999: c.number_format="#,##0"
wb.save(out)
wb=openpyxl.load_workbook(out); print([(w.title,w.max_row-1) for w in wb])
for r in E.iter_rows(min_row=2,values_only=True): print(r)
