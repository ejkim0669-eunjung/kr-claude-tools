print(sa.evaluate(r"""() => [...document.querySelectorAll('*')].filter(e => { const b = e.getBoundingClientRect();
  return b.width > 0 && b.top > 195 && e.children.length == 0 && /^(0[1-9]|1[0-2])$/.test((e.innerText||'').trim()); })
  .map(e => { const b = e.getBoundingClientRect(); return [e.innerText.trim(), Math.round(b.left), Math.round(b.top)]; })"""))
