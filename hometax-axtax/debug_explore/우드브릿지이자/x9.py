exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.mouse.click(700/1.25, 659/1.25); sa.wait_for_timeout(800)
print("칸:", cur())
print("열:", ev(f"()=>{G}.getColumns().filter(c=>c.visible).map(c=>[c.name,c.header&&c.header.text])"))
r = rows()[0]
show = {k:(f'<{len(str(int(v)))}자리>' if isinstance(v,(int,float)) and abs(v)>999 else v) for k,v in r.items() if v not in (None,'')}
print(show)
want = {'am_pay':27586200,'am_inhabit':689650}
print({k:[kk for kk,vv in r.items() if vv==v] for k,v in want.items()})
