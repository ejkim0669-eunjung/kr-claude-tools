# -*- coding: utf-8 -*-
"""아이러브안과의원 신용카드(SAAC0105, 엑셀 매입) 확정가능 줄 전표전송 — 사용자 '전송해줘'(2026-12-16). 200줄씩, 보낸 뒤 재조회로 확인."""
import importlib.util, sys, re, time
sys.stdout.reconfigure(encoding="utf-8")
s = importlib.util.spec_from_file_location("au", r"C:\hometax-axtax\wehago_autoslip_send_axtax.py")
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)
ROWS = """()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
  r.push({key:v.da_sbook+'-'+v.sq_sbook, st:String(v.ty_jungstat), cha:String(v.nm_acctit_cha||'')})}return r}"""
t0 = time.time()
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
    sc = [x for x in ctx.pages if "SAAC0105" in x.url]
    if len(sc) != 1 or "아이러브안과의원" not in sc[0].evaluate("()=>document.body.innerText.slice(0,400)"):
        sys.exit("아이러브안과의원 신용카드 탭이 하나가 아님 — 멈춤")
    sc = sc[0]
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    rows = sc.evaluate(ROWS)
    ok = [r["key"] for r in rows if r["st"] == "1"]
    if any(r["cha"] in ("", "미추천") for r in rows if r["st"] == "1"):
        sys.exit("확정가능인데 계정 빈 줄 — 멈춤")
    print(f"[전] 전체 {len(rows)}줄, 확정가능 {len(ok)}, 그 밖 {len(rows) - len(ok)}", flush=True)
    sent = 0
    while ok:
        part = ok[:au.SEND_BATCH]
        if sc.evaluate(au.CHECK_KEYS, part) != len(part):
            sys.exit("체크 줄 수 다름 — 멈춤")
        res = au.send_checked(sc, fix_ok=False)
        sent += len(part)
        print(f"  전송 {sent}줄 | 완료창: {str(res)[:60]}", flush=True)
        time.sleep(3)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        now = sc.evaluate(ROWS)
        left = [r["key"] for r in now if r["st"] == "1"]
        if set(part) & set(left):
            sys.exit(f"보낸 줄이 아직 확정가능 — 멈춤(보낸 {sent})")
        ok = left
    from collections import Counter
    print("[후] 상태", Counter(r["st"] for r in now), f"[시간] {time.time() - t0:.0f}초")
