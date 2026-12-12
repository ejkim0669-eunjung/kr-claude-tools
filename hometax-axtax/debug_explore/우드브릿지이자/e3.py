exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
got=[]
sa.on("request", lambda r: got.append(r.url.split('/smarta/')[1][:50]) if "/smarta/" in r.url else None)
# 왼쪽 그리드 찾기: nm_krname 필드 가진 그리드에 초점
print(ev(f"()=>{G}.getDataProvider().getFieldNames().slice(0,5)"))
sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3000)
got.clear()
print(ev(f"()=>{G}.getDataProvider().getFieldNames().slice(0,5)"))
ev(f"()=>{G}.setCurrent({{dataRow:0, column:'nm_krname'}})"); sa.wait_for_timeout(3000)
print("setCurrent 뒤 요청:", got)
