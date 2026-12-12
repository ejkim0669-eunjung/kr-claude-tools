def put(label, s):
    row = sa.locator("tr", has=sa.locator("th", has_text=label)).filter(has=sa.locator("input.LSinput")).first
    tgt = row.locator("td").first
    tgt.scroll_into_view_if_needed(); tgt.click(); sa.wait_for_timeout(400)
    a = ev("()=>{const e=document.activeElement;return [e.tagName,e.className,e.maxLength]}")
    if a[0] != "INPUT": raise SystemExit(f"{label}: 입력칸 초점 실패 {a}")
    ev("()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(s) if not s.isdigit() else sa.keyboard.type(s, delay=40)
    sa.wait_for_timeout(300); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    return row.locator("input.LSinput").first.input_value()
