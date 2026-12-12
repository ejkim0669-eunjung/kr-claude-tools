G="Grids.getActiveGrid()"
print(sa.evaluate(f"()=>{{const g={G};const d=g.getDataProvider();return [g.getCurrent(), d.getRowCount(), d.getFieldNames ? d.getFieldNames() : null, d.getJsonRows ? d.getJsonRows(0,-1) : null]}}"))
print(sa.evaluate("()=>{const e=document.activeElement;return [e.tagName,e.className,e.value]}"))
