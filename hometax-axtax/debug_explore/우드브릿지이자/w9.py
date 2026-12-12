exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
sa.get_by_text("원천징수내역", exact=True).first.click(); sa.wait_for_timeout(2500)
print("창:", dlg())
r = ev(f"()=>{G}.getDataProvider().getJsonRows(0,-1)")
for x in r:
    if x.get('cd_srctax') in ('A50','A80','A99'):
        print(x['cd_srctax'], {k:v for k,v in x.items() if v not in (None,'',0,0.0,'0') and not k.startswith('header') and k!='sort'})
