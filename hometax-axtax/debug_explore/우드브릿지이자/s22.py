exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
box = sa.locator("div.fake_inputbox", has=sa.locator("span.fakeinput", has_text="내국인주민등록번호"))
print(box.count())
box.first.locator("button.WSC_LUXButton").click(); sa.wait_for_timeout(2000)
print("창:", dlg())
txt = sa.locator("body").inner_text()
import re
print([l for l in txt.splitlines() if re.match(r"^\s*\[?\d{3}\]?", l)][:40])
