exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
r = rows()
print(len(r))
for x in r: print(x)
