exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
from dohwa_payroll_check_axtax import wht_period, wht_rows
sa.go_back(); sa.wait_for_timeout(3000)
for mn in ("menu_3","menu_2","menu_1","menu_4"):
    sa.locator("a#"+mn).click(); sa.wait_for_timeout(1200)
    if sa.locator("a#SWTA0101.text_link").count(): break
print("메뉴:", mn)
sa.locator("a#SWTA0101.text_link").click(); sa.wait_for_timeout(6000)
for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
print("창:", dlg())
wht_period(sa, 11)
got=[]
sa.on("response", lambda r: got.append(r) if "swta0101" in r.url.lower() else None)
sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(4000)
print("조회 뒤 창:", dlg())
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:90])
    try: json.dump(r.json(), open(os.path.join(HERE,"s0103",f"wht_{i}.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
