exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
VALS = """() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<210&&b.width>0}).map(e=>e.innerText.trim())"""
sa.mouse.click(702, 454); sa.wait_for_timeout(800)
v = sa.evaluate(VALS); print(v)
if v != ['2026','11']*4: raise SystemExit("기간 안 맞음")
got=[]
sa.on("response", lambda r: got.append(r) if "swta0101" in r.url.lower() else None)
sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(4000)
print("창:", dlg())
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:90])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0103",f"wht_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
