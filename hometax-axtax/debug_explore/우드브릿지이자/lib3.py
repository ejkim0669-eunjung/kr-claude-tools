def cell(col, s):
    if cur()!=col: raise SystemExit(f"{col} 칸이어야 하는데 {cur()} — 멈춤")
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    ev("()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.type(s, delay=60); sa.wait_for_timeout(300)
    v = ev("()=>document.activeElement.value")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1200)
    print(f"{col}: 입력칸={v!r} → 다음칸={cur()} 창={dlg()}")
