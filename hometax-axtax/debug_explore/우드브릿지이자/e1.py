exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text="2026."))
box.first.click(); sa.keyboard.type("11", delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(600)
got=[]
sa.on("response", lambda r: got.append(r) if "/smarta/" in r.url else None)
sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3000)
n=len(got); print("조회:", [r.url.split('/smarta/')[1][:60] for r in got])
sa.mouse.click(130/1.25, 285/1.25); sa.wait_for_timeout(3000)
for r in got[n:]:
    u=r.url.split('/smarta/')[1]; print("클릭:", r.request.method, u[:110])
    try:
        j=r.json(); json.dump(j, open(os.path.join(HERE,"s0103","e_"+u.split('?')[0].replace('/','_')+".json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
