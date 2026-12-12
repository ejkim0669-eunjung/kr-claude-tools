sa.locator("a#SWET0101.text_link").click(); sa.wait_for_timeout(6000)
for _ in range(2):
    d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible")
    if d.count(): print("창:", d.first.inner_text()[:60].replace("\n"," / ")); d.first.locator("button", has_text="확").first.click(); sa.wait_for_timeout(800)
print(sa.locator("h1:visible, h2:visible").all_inner_texts()[:3])
