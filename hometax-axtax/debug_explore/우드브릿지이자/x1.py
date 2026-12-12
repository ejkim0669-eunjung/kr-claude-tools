exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text="2026."))
if box.count()!=1: raise SystemExit(f"월 칸 {box.count()}")
box.first.click(); sa.keyboard.type("11", delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(600)
print("조건:", box.locator(".fakeinput").all_inner_texts())
got=[]
sa.on("response", lambda r: got.append(r) if "swet0114" in r.url.lower() else None)
sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3500)
print("창:", dlg())
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:90])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0114",f"q_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
