exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
for _ in range(2):
    sa.keyboard.press("Enter"); sa.wait_for_timeout(800); print("칸:", cur(), dlg())
print(rows()[1])
