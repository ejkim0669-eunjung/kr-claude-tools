# 화면 안 건드림: 고친 줄·건너뛴 줄·확인 필요한 줄 → 바탕화면 엑셀. 고친 줄은 백업\N_수정전.json(todo) + 로그 '모두 맞음' 인 회사만
import json,os,re,sys,glob,collections,datetime
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment
sys.stdout.reconfigure(encoding="utf-8"); H=os.path.dirname(os.path.abspath(__file__)); BK=r"C:\hometax-axtax\백업\카드매입재전송_20261225"
J=lambda p:json.load(open(p,encoding="utf-8"))
todo=J(H+"/고칠줄.json"); fixed=set(); tgt={}
for f in glob.glob(BK+"/*_수정전.json"):
    i=int(re.match(r"\d+",os.path.basename(f))[0])
    if os.path.exists(f.replace("수정전.json","삭제줄.json.done")):
        for t in J(f)["todo"]: fixed.add((i,t["key"]))
skip={(int(re.search(r"_(\d+)",f)[1]),k):w for f in glob.glob(H+"/건너뜀_*.json") for k,w in J(f).items()}
names={}
for f in glob.glob(H+"/줄_*.json"):
    for r in next(iter(J(f)["items"].values()),[]): names[r["cd_acctit_cha"]]=r["nm_acctit_cha"]
T={"57":"공제(57.카과)","3":"불공제(일반전표)","58":"면세(58.카면)"}
wb=Workbook(); A=wb.active; A.title="고친 줄"; B=wb.create_sheet("확인 필요"); C=wb.create_sheet("참고")
def head(ws,h,w):
    ws.append(h)
    for c,x in zip(ws[1],w): c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="DDEBF7"); ws.column_dimensions[c.column_letter].width=x
    ws.freeze_panes="A2"
head(A,["회사","날짜","가맹점","합계금액","고치기 전","고친 뒤","전 계정","새 계정","까닭"],[24,12,30,14,16,18,20,20,30])
for X in(B,C): head(X,["회사","날짜","가맹점","업종","합계금액","지금 유형","지금 계정","확인할 내용"],[24,12,30,24,14,18,20,60])
d=lambda s:f"{s[:4]}-{s[4:6]}-{s[6:]}"
for t in todo:
    if (t["idx"],t["key"]) in fixed: A.append([t["name"],d(t["da"]),t["nm"],t["total"],T["57"],T[t.get("to") or "3"],names.get(t["cha"]),names.get(t["acct"] or t["cha"]),t["why"]])
seen={(t["idx"],t["key"]) for t in todo}
for r in J(H+"/규칙판정.json"):
    k=(r["idx"],f"{r['da_sbook']}-{r['sq_sbook']}")
    if k in fixed or r["idx"] in(89,85,86): continue   # 89=74와 같은 회사, 85·86=면세라 전부 불공제가 맞음
    if r["idx"]==76 and "공제 불가" in "/".join(r["p"]): continue   # 간이과세자라 부가세 0 이 정상(사용자 2026-12-06)
    w=" / ".join(r["p"])
    if k in seen: w="규칙상 불공제인데 고치지 못함: "+skip.get(k,"미처리")
    elif r["idx"]==69: w="한미 제외 지시로 고치지 않음 — "+w
    elif "58→57" in w: w="이전에는 면세(58)였는데 공제(57)로 전송됨"
    W=B
    if k in seen: pass
    elif r["ty_jungstat"]=="4": W=C; w="매입매출전표에 같은 날짜·금액·상호 전표가 이미 있음 — 보내지 않는 것이 맞음"
    elif k==(16,"20261015-21336"): W=C; w="장부는 12/5에 이미 운반비로 고쳐져 있음(카드 화면에만 예전 계정) — 고칠 것 없음"
    elif "엉뚱한" in w: w="비용이 아닌 계정으로 들어감 — 맞는 계정 확인"
    elif r["idx"]==69: w="한미식품 제외 지시에 따라 고치지 않음(같은 회사로 봄) — 이전 전표와 유형이 다름"
    elif "58→57" in "/".join(r["p"]): pass
    elif r["idx"]==6 and "나이스정보" in r["nm_trade"]: w="이전에는 지급수수료였는데 차량유지비로 들어감"
    else:
        W=C; m=re.search(r"(섞임|전부) (\d+)→(\d+)",w); n={"57":"공제","3":"불공제","58":"면세"}
        if "계정 다름" in w: w="이전 전표와 비용 계정이 다름"
        elif m: w=f"이전 전표는 {'모두' if m[1]=='전부' else '주로'} {n[m[2]]}인데 {n[m[3]]}로 감"+(" (이전 처리가 섞여 있음)" if m[1]=="섞임" else "")
        elif "새 가맹점" in w: m=re.search(r"(\d+)→(\d+)",w); w=f"처음 나온 가맹점 — 업종·상호 글자로는 {n[m[1]]} 쪽인데 {n[m[2]]}로 감"
        elif "공제 불가" in w: w="간이·면세 가맹점인데 공제로 감 (이전 전표도 공제)"
    W.append([r["name"],d(str(r["da_sbook"])),r["nm_trade"],r.get("bizcate"),int(r["mn_total"]),("미전송·중복전표" if r["ty_jungstat"]=="4" else T.get(r["ty_mth2"],r["ty_mth2"])),r["nm_acctit_cha"],w])
for ws,c in((A,"D"),(B,"E"),(C,"E")):
    ws.auto_filter.ref=ws.dimensions
    for x in ws[c][1:]: x.number_format="#,##0"
out=os.path.join(os.path.expanduser("~"),"Desktop",f"카드매입_7-11월_재점검_{datetime.date.today():%Y%m%d}.xlsx"); wb.save(out)
w=load_workbook(out); print(out,{s.title:s.max_row-1 for s in w}); assert not any("→" in str(x[7]) for t in("확인 필요","참고") for x in w[t].iter_rows(min_row=2,values_only=True)); assert w["고친 줄"].max_row-1==len(fixed)
