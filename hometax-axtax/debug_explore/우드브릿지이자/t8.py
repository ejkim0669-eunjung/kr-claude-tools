exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
for _ in range(5): sa.keyboard.press("ArrowDown"); sa.wait_for_timeout(250)
sa.screenshot(path=os.path.join(HERE,"k2.png"))
