exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.mouse.click(300/1.25, 333/1.25); sa.wait_for_timeout(3000)
print("창:", dlg())
print("왼쪽:", rows()[0])
