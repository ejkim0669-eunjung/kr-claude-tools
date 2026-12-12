exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
print("창:", dlg(), "칸:", cur()); r=rows()[0]; print({k:r[k] for k in ('cd_income','cd_taxtype','nm_taxtype','cd_fgoods','nm_fgoods')})
if cur()=="cd_fgoods" or cur()=="fGoods":
    sa.keyboard.press("F2"); sa.wait_for_timeout(2000); print("창2:", dlg())
