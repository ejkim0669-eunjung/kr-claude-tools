exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
reqs=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:60]) if "/smarta/" in r.url and r.method!="GET" else None)
sa.get_by_role("button", name="마감", exact=True).click(); sa.wait_for_timeout(2500)
print("창:", dlg()); print("요청:", reqs)
