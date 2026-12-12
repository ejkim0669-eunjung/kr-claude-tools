exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
box = sa.locator("div.fake_inputbox", has=sa.locator("span.fakeinput", has_text="[321]"))
box.first.locator("button.WSC_LUXButton").click(); sa.wait_for_timeout(2000)
print("창:", dlg())
