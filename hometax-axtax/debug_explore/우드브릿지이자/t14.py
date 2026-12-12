exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read()); exec(open(os.path.join(HERE,"lib3.py"),encoding="utf-8").read())
cell("am_pay", "27586200")
if cur()=="rt_tax": cell("rt_tax", "25")
r=rows()[0]; print({k:r[k] for k in ('am_pay','rt_tax','am_income','am_corp','am_inhabit','am_farm','am_sum','rt_interest')})
