exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
print("칸:", cur(), rows())
sa.keyboard.press("F2"); sa.wait_for_timeout(2000); print("창:", dlg())
