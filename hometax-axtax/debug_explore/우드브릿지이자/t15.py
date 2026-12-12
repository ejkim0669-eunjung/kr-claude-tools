exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read()); exec(open(os.path.join(HERE,"lib3.py"),encoding="utf-8").read())
for _ in range(5):
    if cur()=="rt_interest": break
    sa.keyboard.press("Enter"); sa.wait_for_timeout(700); print("칸:", cur(), dlg())
r0=rows()[0]
cell("rt_interest", "4.6")
r=rows()[0]; print("이자율:", r['rt_interest'], "/ 금액 안 바뀜:", all(r0[k]==r[k] for k in ('am_pay','am_corp','am_inhabit','am_sum')))
