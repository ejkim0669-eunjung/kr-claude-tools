exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="완료")
d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(2500)
print("창:", dlg())
