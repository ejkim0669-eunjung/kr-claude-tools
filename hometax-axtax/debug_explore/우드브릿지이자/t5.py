exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
print(ev(f"()=>{G}.getColumns().map(c=>[c.name, c.header&&c.header.text, c.visible])"))
