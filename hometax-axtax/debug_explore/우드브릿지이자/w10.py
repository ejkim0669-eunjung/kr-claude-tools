exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
reqs=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:70]) if "/smarta/" in r.url and r.method!="GET" else None)
b = sa.locator("button:visible", has_text="저장"); print("저장 버튼:", b.count(), b.all_inner_texts())
b.filter(has_text="저장").first.click(); sa.wait_for_timeout(2500)
print("창1:", dlg())
