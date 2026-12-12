# -*- coding: utf-8 -*-
"""홈택스: 화면(tonghap/card/cash)으로 메뉴 이동만 한 뒤 끝. 조회는 hometax_axtax.py 명령으로 따로.
사용: python -I ht_run.py tonghap|card|cash|inv"""
import sys, time
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import hometax_axtax as h
class Inv:
    title = "전자(세금)계산서 합계표조회"; menu_item_id = "menuAtag_0602050000"; arrival_heading = "합계표"
scr = {"inv": Inv, "tonghap": h.TonghapScreen, "card": h.CardScreen, "cash": h.CashScreen}[sys.argv[1]]()
h.navigate_to_screen(scr, time.time() + 180, notify_every=60)
print("도착:", scr.title)
