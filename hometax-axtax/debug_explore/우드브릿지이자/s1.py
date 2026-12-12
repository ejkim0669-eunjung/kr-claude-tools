d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible")
if d.count() and "노무제공자" in d.first.inner_text():
    d.first.get_by_text("확 인", exact=True).click(); sa.wait_for_timeout(800)
print("창:", sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").count())
