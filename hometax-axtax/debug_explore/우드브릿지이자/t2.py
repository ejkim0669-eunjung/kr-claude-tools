exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
got=[]
sa.on("response", lambda r: got.append(r) if "swet0103" in r.url else None)
sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3500)
print("창:", dlg())
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:110])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0103",f"q_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
