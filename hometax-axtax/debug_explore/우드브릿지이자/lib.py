G="Grids.getActiveGrid()"
def ev(js): return sa.evaluate(js)
def cur(): return ev(f"()=>{G}.getCurrent().column")
def text_cell(s):
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    ev("()=>document.activeElement.select()")
    sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(s); sa.wait_for_timeout(250)
    v = ev("()=>document.activeElement.value")
    if v.replace(",", "") != s: raise SystemExit(f"입력칸 값 확인 실패({v[:20]}) — 멈춤")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1000)
def dlg(): return [t[:200].replace("\n"," / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
def rows(): return ev(f"()=>{G}.getDataProvider().getJsonRows(0,-1)")
