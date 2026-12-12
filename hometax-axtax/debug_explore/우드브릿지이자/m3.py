exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
reqs=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:60]) if "/smarta/" in r.url and r.method!="GET" else None)
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="원천징수 신고")
if d.count()!=1: raise SystemExit(f"안내창 {d.count()}개")
d.get_by_role("button", name="확인", exact=True).first.click(); sa.wait_for_timeout(4000)
print("창:", dlg()); print("요청:", reqs)
print("버튼:", [t for t in sa.locator("button:visible").all_inner_texts() if '마감' in t])
