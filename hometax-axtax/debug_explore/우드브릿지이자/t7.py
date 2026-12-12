exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.mouse.click(1225/1.25, 327/1.25); sa.wait_for_timeout(500); print("칸:", cur())
sa.keyboard.press("F2"); sa.wait_for_timeout(2000); print("창:", dlg())
