# -*- coding: utf-8 -*-
"""읽기만: 한미에프앤에프 일반전표 2026·2025 1/1~12/31 → slip_2026.json·slip_2025.json. 2025 는 기수 바꿔 읽고 끝나면 2026 으로 돌림 (대진메탈 read_2025.py 방식)"""
import sys, os, json
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE))); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w, wehago_invest_check_axtax as inv
from playwright.sync_api import sync_playwright
w.FIRM = "한미에프앤에프"
import wehago_card_cash_match_axtax as cm
_pq = cm.pick_quick
def _pick(main, label, name=None):   # 같은 번호에 '[XXX] … 사용안함,전세무대리인자료' 카드가 하나 더 있음 → 그 카드 뺌
    b = _pq(main, label, name)
    keep = [i for i in range(b.count()) if "사용안함" not in b.nth(i).evaluate("b=>{let e=b;for(let k=0;k<8&&e.innerText.length<60;k++)e=e.parentElement;return e.innerText}")]
    return b.nth(keep[0]) if len(keep) == 1 else b
cm.pick_quick = _pick
years = [int(a) for a in sys.argv[1:]] or [2026, 2025]
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(real)
    try:
        for y in years:
            if y != 2026: inv.set_year(real, y); sa = w.open_slip(real)
            if f"{y}.01.01" not in inv.hdr(sa): raise SystemExit(f"머리가 {y} 아님: " + inv.hdr(sa))
            rows = w.show_period(sa, "0101", "1231")
            json.dump(rows, open(os.path.join(HERE, f"slip_{y}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
            print(y, "일반전표", len(rows), "줄")
    finally:
        if years != [2026]: inv.set_year(real, 2026); print("기수 돌림:", inv.hdr(sa))
