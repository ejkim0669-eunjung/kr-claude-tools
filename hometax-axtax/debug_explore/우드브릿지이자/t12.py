exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read()); exec(open(os.path.join(HERE,"lib3.py"),encoding="utf-8").read())
cell("dd_pay", "16")
r=rows()[0]; print({k:r[k] for k in ('ym_rvrs','ym_pay','dd_pay')})
