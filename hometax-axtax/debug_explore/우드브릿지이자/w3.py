FIND = r"""(x) => [...document.querySelectorAll('*')].filter(e => { const b = e.getBoundingClientRect();
  return b.width > 0 && b.top > 195 && e.children.length == 0 && (e.innerText||'').trim() == '11' && Math.abs(b.left - x) < 80; })
  .map(e => { const b = e.getBoundingClientRect(); return [b.left + b.width/2, b.top + b.height/2, e.tagName]; })"""
for i, x in enumerate([202, 355, 574, 728]):
    if i: sa.mouse.click(x, 189); sa.wait_for_timeout(900)
    pos = sa.evaluate(FIND, x - 40); print(x, pos)
    if len(pos) != 1: raise SystemExit("11 항목 찾기 실패")
    sa.mouse.click(pos[0][0], pos[0][1]); sa.wait_for_timeout(800)
print(sa.evaluate("""() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<210&&b.width>0}).map(e=>e.innerText.trim())"""))
