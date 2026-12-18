# -*- coding: utf-8 -*-
"""열려 있는 아이러브안과의원 SmartA 전체메뉴 → 자동전표처리 '신용카드' 새 탭 → 매입·전표상태 전체 조회 → rows.json. 읽기만, 금액 출력 안 함."""
import importlib.util, json, os, sys, collections, re
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
s = importlib.util.spec_from_file_location("au", r"C:\hometax-axtax\wehago_autoslip_send_axtax.py")
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
    sas = [x for x in ctx.pages if "smarta.wehago.com" in x.url]
    sa = [x for x in sas if "아이러브안과의원" in x.evaluate("()=>document.body.innerText.slice(0,300)")]
    if len(sa) != 1: sys.exit(f"아이러브안과의원 SmartA 탭 {len(sa)}개")
    sa = sa[0]
    old = [x for x in ctx.pages if "saac0105" in x.url.lower() or "SAAC0105" in x.url]
    if old: sc = old[0]; print("이미 열린 신용카드 탭 씀")
    else:
        link = sa.locator("text=/^\\s*신용카드\\s*$/").first
        with ctx.expect_page(timeout=20000) as np: link.click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
    print("탭", sc.url[:100])
    if "아이러브안과의원" not in sc.evaluate("()=>document.body.innerText.slice(0,400)"): sys.exit("신용카드 탭 상호 다름 — 멈춤")
    au.cc_prepare(sc, "매입", "0101")
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    info = sc.evaluate("""()=>{const g=Grids.getActiveGrid(); if(!g) return null; const rows=[];
      for(let i=0;i<g.getItemCount();i++) rows.push(g.getValues(i));
      return {cols:g.getColumns().filter(c=>c.visible).map(c=>c.name+'='+((c.header&&c.header.text)||'')), rows}}""")
    rows = info["rows"]; print("줄", len(rows)); print("칸", info["cols"])
    json.dump(rows, open(os.path.join(HERE, "rows.json"), "w", encoding="utf-8"), ensure_ascii=False)
    C = collections.Counter
    print("상태", C(str(r.get("ty_jungstat")) for r in rows), "유형", C(str(r.get("ty_mth2")) for r in rows))
    print("기간", min(r["da_sbook"] for r in rows), max(r["da_sbook"] for r in rows))
    print("차변", C((r.get("cd_acctit_cha"), r.get("nm_acctit_cha")) for r in rows).most_common(30))
    print("대변", C((r.get("cd_acctit_dae"), r.get("nm_acctit_dae")) for r in rows).most_common(5))
    print("품명=거래처", sum(str(r.get("nm_remark") or "").strip() == str(r.get("nm_trade") or "").strip() for r in rows))
    print("원장·이사 거래처", C((r.get("cd_trade"), r.get("nm_trade")) for r in rows if re.search("원장|이사", str(r.get("nm_trade")))))
    print("다른 칸 이름", sorted(rows[0].keys()))
