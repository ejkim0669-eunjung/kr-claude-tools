for i in range(5,12):
    sa.mouse.move(950, 450); sa.mouse.wheel(0, 900); sa.wait_for_timeout(700)
    sa.screenshot(path=os.path.join(HERE, f"code_{i}.png"), clip={"x":634,"y":245,"width":655,"height":400})
