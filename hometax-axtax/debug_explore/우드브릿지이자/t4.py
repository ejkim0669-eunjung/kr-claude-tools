exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
print("창:", dlg()); print("칸:", cur()); print(rows())
