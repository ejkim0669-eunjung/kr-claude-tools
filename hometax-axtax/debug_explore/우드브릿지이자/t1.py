exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text="2026."))
print("칸:", box.count())
box.first.click(); sa.keyboard.type("11", delay=80); sa.keyboard.press("Tab"); sa.wait_for_timeout(600)
print("조건:", box.locator(".fakeinput").all_inner_texts(), sa.locator("span.fakeinput:visible").all_inner_texts()[:2])
