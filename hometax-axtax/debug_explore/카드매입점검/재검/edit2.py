p=r"C:\hometax-axtax\debug_explore\카드매입점검\재검\scan.py"; s=open(p,encoding="utf-8").read()
for a,b in (("time.time() - quiet < 30","time.time() - quiet < 6"),("> 14400","> 36000"),("4시간","10시간"),("time.sleep(5)","time.sleep(2)")):
    assert s.count(a)==1,a; s=s.replace(a,b)
open(p,"w",encoding="utf-8").write(s)
