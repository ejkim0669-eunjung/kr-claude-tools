exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
reqs=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:70]) if "/smarta/" in r.url and r.method!="GET" else None)
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="저장 하시겠습니까")
if d.count()!=1: raise SystemExit("저장 확인창 없음")
d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(3500)
print("창:", dlg()); print("요청:", reqs)
