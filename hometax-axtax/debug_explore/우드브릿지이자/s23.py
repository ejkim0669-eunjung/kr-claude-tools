exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.mouse.dblclick(900, 469); sa.wait_for_timeout(1500)
print("창:", dlg())
print(sa.locator("span.fakeinput:visible").all_inner_texts()[:10])
