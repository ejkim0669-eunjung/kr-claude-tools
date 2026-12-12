VALS = """() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<210&&b.width>0}).map(e=>e.innerText.trim())"""
sa.mouse.click(547, 454); sa.wait_for_timeout(800); print(sa.evaluate(VALS))
sa.mouse.click(728, 189); sa.wait_for_timeout(1200)
sa.screenshot(path=os.path.join(HERE,"k3.png"))
