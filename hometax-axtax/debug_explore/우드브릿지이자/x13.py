exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text="2026."))
box.first.click(); sa.keyboard.type("11", delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(600)
if box.locator(".fakeinput").all_inner_texts()!=['2026.11']: raise SystemExit("월 안 맞음")
got=[]
sa.on("response", lambda r: got.append(r) if "swet0114" in r.url.lower() else None)
sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3500)
sa.mouse.click(300/1.25, 333/1.25); sa.wait_for_timeout(3000)
for i,r in enumerate(got):
    try: json.dump(r.json(), open(os.path.join(HERE,"s0114",f"재조회_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
sa.mouse.click(700/1.25, 659/1.25); sa.wait_for_timeout(800)
r = rows()[0]
want = {'str_7':'202611','str_5':'202611','str_6':'16','mn_1':27586200,'str_12':25,'mn_2':6896550,'mn_3':689650,'str_11':'11680','str_13':4.6}
print({k:('같음' if str(r.get(k))==str(v) else '다름') for k,v in want.items()}, "| 납세지명:", r.get('str_16'))
print("창:", dlg())
