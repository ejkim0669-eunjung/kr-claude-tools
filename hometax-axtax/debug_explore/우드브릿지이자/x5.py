exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
reqs=[]; got=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:80]) if "/smarta/" in r.url and r.method!="GET" else None)
sa.on("response", lambda r: got.append(r) if "swet0114" in r.url.lower() else None)
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="이자배당자료 불러오기")
if d.locator(".fakeinput").all_inner_texts() != ['2026.11','2026.11']: raise SystemExit("기간 다름")
d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(4000)
print("창:", dlg()); print("쓰기요청:", reqs)
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:80])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0114",f"load_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
