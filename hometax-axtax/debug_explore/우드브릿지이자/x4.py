exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="이자배당자료 불러오기")
if d.count()!=1: raise SystemExit("창 없음")
boxes = d.locator(".fake_inputbox:visible")
print("칸:", boxes.count(), boxes.locator(".fakeinput").all_inner_texts())
for i in range(boxes.count()):
    boxes.nth(i).click(); sa.keyboard.type("11", delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(500)
print("뒤:", boxes.locator(".fakeinput").all_inner_texts())
