exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
t = sa.evaluate("""()=>[...document.querySelectorAll('*')].filter(e=>e.children.length===0&&(e.textContent||'').includes('[법인지방소득세이자배당특별징수]')).map(e=>e.textContent.trim().slice(0,400))""")
print("TIP:", t)
# 불러오기 옆 화살표만 눌러 목록 보기
btn = sa.locator("button:visible", has_text="불러오기").first
bb = btn.bounding_box(); print(bb)
sa.mouse.click(bb["x"]+bb["width"]+8, bb["y"]+bb["height"]/2); sa.wait_for_timeout(800)
print([x for x in sa.locator("li:visible, a:visible").all_inner_texts() if x.strip()][:20])
