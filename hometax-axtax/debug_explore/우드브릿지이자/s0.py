exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read()); print(sa.url[:90]); print("창:", dlg()); print([t for t in sa.locator("button:visible").all_inner_texts() if "마감" in t])
