# -*- coding: utf-8 -*-
"""열린 SAAC0105(신용카드) 탭 그리드를 지금 조건 그대로 읽어 rows.json. 읽기만, 금액 출력 안 함."""
import json, os, sys, collections, re
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sc = [x for x in ctx.pages if "SAAC0105" in x.url]
    if len(sc) != 1: sys.exit(f"신용카드 탭 {len(sc)}개")
    sc = sc[0]
    if "아이러브안과의원" not in sc.evaluate("()=>document.body.innerText.slice(0,400)"): sys.exit("상호 다름")
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    rows = sc.evaluate("""()=>{const g=Grids.getActiveGrid(); const r=[]; for(let i=0;i<g.getItemCount();i++) r.push(g.getValues(i)); return r}""")
json.dump(rows, open(os.path.join(HERE, sys.argv[1] if len(sys.argv)>1 else "rows.json"), "w", encoding="utf-8"), ensure_ascii=False)
C = collections.Counter
print("줄", len(rows), "상태", C(str(r.get("ty_jungstat")) for r in rows), "유형", C(str(r.get("ty_mth2")) for r in rows))
print("기간", min(r["da_sbook"] for r in rows), max(r["da_sbook"] for r in rows))
print("차변", C((r.get("cd_acctit_cha"), r.get("nm_acctit_cha")) for r in rows).most_common(40))
print("대변", C((r.get("cd_acctit_dae"), r.get("nm_acctit_dae")) for r in rows).most_common(5))
print("품명=거래처", sum(str(r.get("nm_remark") or "").strip() == str(r.get("nm_trade") or "").strip() for r in rows))
print("Code 있음", sum(bool(r.get("cd_trade")) for r in rows))
print("칸", sorted(rows[0].keys()))
