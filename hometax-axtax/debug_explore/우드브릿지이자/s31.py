exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
reqs=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:80]) if "/smarta/" in r.url and r.method!="GET" else None)
sa.mouse.click(117/1.25, 222/1.25); sa.wait_for_timeout(2500)
print("창:", dlg()); print(reqs)
