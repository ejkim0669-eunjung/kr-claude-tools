exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
reqs=[]
sa.on("request", lambda r: reqs.append(r.method+" "+r.url.split("/smarta/")[-1][:60]) if "/smarta/" in r.url and r.method!="GET" else None)
sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
print("창:", dlg()); r=rows()[0]; print("납세지:", r.get('str_11'), r.get('str_16'), "| 칸:", cur())
# 줄 확정 위해 아래 빈 줄로 이동
sa.mouse.click(700/1.25, 694/1.25); sa.wait_for_timeout(2000)
print("창2:", dlg(), "쓰기요청:", reqs)
