# -*- coding: utf-8 -*-
"""읽기만: 지금 탭(이 회사, 화면 = MENU)에서 '조회' → api.wehago.com/smarta/<menu> GET 응답 저장. 기간은 화면 기본.
  read_api.py SACL0104 tb_2026.json    → 합계잔액시산표 account 응답 하나(main_rows: llp 차변잔액·rrp 대변잔액)
  read_api.py SACL0106 pl_2025.json    → 손익계산서 응답 목록[{url, body}] (전기 칸 mn_btotal1|2 = 지난해 1~12월)
  read_api.py SACL0107 mfg_2025.json   → 제조원가명세서 응답 목록(전기 before_p|before_sum)"""
import sys, os, re
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
sys.stdout.reconfigure(encoding="utf-8")
import cfg, axtax_common as cm
from playwright.sync_api import sync_playwright
MENU, OUTF = sys.argv[1], sys.argv[2]
with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
    sa = [x for x in real.pages if cfg.mine(x) and MENU in x.url]
    if len(sa) != 1: raise SystemExit(f"{MENU} 탭 {len(sa)}개")
    sa = sa[0]
    if cm.is_login(sa): raise SystemExit("로그인 화면 — 멈춤")
    log = []
    sa.on("response", lambda r: log.append(r) if f"api.wehago.com/smarta/{MENU.lower()}" in r.url and r.request.method == "GET" and r.status == 200 else None)
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(7000)
    if MENU == "SACL0104":
        acc = [r for r in log if "sacl0104/account/" in r.url]
        if len(acc) != 1: raise SystemExit(f"account 응답 {len(acc)}개")
        body = acc[0].json(); body = body.get("resultData", body) if isinstance(body, dict) else body
        if not body.get("main_rows"): raise SystemExit("시산표 줄 없음")
        cfg.save(OUTF, body); print("시산표", len(body["main_rows"]), "줄")
    else:
        ok = [r for r in log if isinstance(r.json(), list) and r.json()]
        if not ok: raise SystemExit(f"{MENU} 응답 없음: " + str([re.sub(r'[?&]timestamp.*', '', r.url)[-60:] for r in log]))
        cfg.save(OUTF, [{"url": r.url, "body": r.json()} for r in ok]); print(MENU, "응답", len(ok), "개,", len(ok[0].json()), "줄")
