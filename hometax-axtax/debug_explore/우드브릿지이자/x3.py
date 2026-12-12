exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
reqs=[]; got=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:80]) if "/smarta/" in r.url and r.method!="GET" else None)
sa.on("response", lambda r: got.append(r) if "swet0114" in r.url.lower() else None)
it = sa.locator("li:visible, a:visible").filter(has_text="이자배당자료불러오기")
print("항목:", it.count())
it.last.click(); sa.wait_for_timeout(2500)
print("창:", dlg()); print("쓰기요청:", reqs)
for i,r in enumerate(got):
    print(i, r.request.method, r.url.split('/smarta/')[1][:80])
