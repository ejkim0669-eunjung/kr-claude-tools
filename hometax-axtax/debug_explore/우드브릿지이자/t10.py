exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").first
d.locator("button:visible", has_text="확인").first.click(); sa.wait_for_timeout(800)
print("창:", dlg())
# 아래 지급내역 첫 칸 클릭
sa.mouse.click(700/1.25, 595/1.25); sa.wait_for_timeout(800)
print("칸:", cur())
print(ev(f"()=>{G}.getColumns().map(c=>[c.name, c.fieldName, c.header&&c.header.text, c.visible])"))
