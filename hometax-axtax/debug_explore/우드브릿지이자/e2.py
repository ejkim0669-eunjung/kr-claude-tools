exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json, time
t0=time.time()
sa.go_back(); sa.wait_for_timeout(2500)
print("메뉴 보임:", sa.locator("a#menu_8:visible").count())
sa.locator("a#menu_8").click(); sa.wait_for_timeout(1200)
sa.locator("a#SWET0114.text_link").click(); sa.wait_for_timeout(4000)
print("창:", dlg(), "열기", round(time.time()-t0,1), "초")
box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text="2026."))
box.first.click(); sa.keyboard.type("11", delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(600)
got=[]
sa.on("response", lambda r: got.append(r) if "/smarta/" in r.url else None)
sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3000)
n=len(got)
sa.mouse.click(300/1.25, 333/1.25); sa.wait_for_timeout(3000)
for r in got:
    u=r.url.split('/smarta/')[1]; print(r.request.method, u[:100])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0114","e_"+u.split('?')[0].replace('/','_')+".json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
