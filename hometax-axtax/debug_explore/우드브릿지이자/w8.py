exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
got=[]
sa.on("response", lambda r: got.append(r) if "/smarta/" in r.url and "swta" in r.url.lower() else None)
sa.get_by_text("부표-법인원천", exact=True).first.click(); sa.wait_for_timeout(3000)
print("창:", dlg())
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:90])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0103",f"corp_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
