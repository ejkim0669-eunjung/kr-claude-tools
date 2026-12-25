"""사회보험추가 폴더 국민연금 PDF: 결정년월·상호·읽은 인원=산출인원(pension 안 assert) 확인. 크롬에 붙지 않음."""
import sys,glob,os,re; sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_ins_join_leave_axtax as w, wehago_payroll_check_axtax as pc
D=r"C:\Users\admin\Desktop\사회보험추가_2026년12월"; k=lambda s: re.sub(r"[\s()（）]|주식회사|주|（주）","",s)
for i,n,b in pc.load_targets({3,4,5,6,14,15,32,69,70,85}):
    f=glob.glob(os.path.join(glob.escape(os.path.join(D,n)),"국민연금_2차*.pdf"))
    if not f: print(i,"없음"); continue
    t=w.pdf_text(f[0]); s=re.sub(r"\s","",t)
    try: c=len(w.pension(t))
    except Exception as e: c="읽기 실패 "+repr(e)[:120]
    print(i,"12월",bool(re.search(r"2026년?-?12월?",s)),"| 상호",k(n) in k(s),"| 관리번호",(b+"0") in re.sub(r"\D","",s),"| 읽은 인원",c)
