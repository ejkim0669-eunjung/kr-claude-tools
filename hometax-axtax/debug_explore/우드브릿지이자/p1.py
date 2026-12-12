js = """() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();
    return b.top>170&&b.top<210&&b.width>0}).map(e=>{const b=e.getBoundingClientRect();return [e.innerText.trim(), Math.round(b.left), Math.round(b.right), Math.round(b.top), Math.round(b.bottom)]})"""
print(sa.evaluate(js))
t = sa.evaluate(js)[1]
sa.mouse.click(t[2]-12, (t[3]+t[4])/2); sa.wait_for_timeout(1000)
