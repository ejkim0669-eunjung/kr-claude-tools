exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
for _ in range(4):
    if cur()=="am_pay": break
    sa.keyboard.press("Enter"); sa.wait_for_timeout(800); print("칸:", cur(), dlg())
