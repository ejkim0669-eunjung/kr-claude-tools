exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.mouse.click(620, 258); sa.wait_for_timeout(500); print("칸:", cur())
sa.keyboard.press("F2"); sa.wait_for_timeout(2000); print(dlg())
