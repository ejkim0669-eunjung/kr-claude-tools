exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
with sa.expect_response(lambda r: "/smarta/swet0103/?" in r.url and "ym_pay=202611" in r.url, timeout=30000) as rr:
    sa.locator("button:visible", has_text="조회").first.click()
d = rr.value.json(); sa.wait_for_timeout(2500)
json.dump(d, open(os.path.join(HERE,"s0103","재조회_202611.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
print("소득자 줄:", len(d.get("grp1",[])), [ (x.get("nm_krname"), x.get("cd_income")) for x in d.get("grp1",[])])
sa.mouse.click(130/1.25, 285/1.25); sa.wait_for_timeout(3000)
sa.mouse.click(700/1.25, 595/1.25); sa.wait_for_timeout(800)
r = rows()[0]
want = {'ym_rvrs':'202611','ym_pay':'202611','dd_pay':'16','am_pay':27586200,'rt_tax':25,'am_corp':6896550,'am_inhabit':689650,'am_sum':7586200,'rt_interest':4.6}
print({k: ('같음' if str(r.get(k))==str(v) or r.get(k)==v else '다름') for k,v in want.items()})
