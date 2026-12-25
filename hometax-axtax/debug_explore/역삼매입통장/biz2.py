"""본점 12월 일반전표 접대비 2줄(12/14 개업·12/15 모친상): 거래처 = 적요 그대로, 코드 = 거래처등록 창에서 새로(이름이 같을 때만). [--apply](★쓰기). 끝에 두 줄 말고 그대로인지 대조."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
W.firm_tab = Y.firm_tab; DLG = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
NAMES = {"20261214": "미래김을령개업", "20261215": "국민황대철모친상"}
st = lambda v: str(v or "").strip(); hit = lambda r: str(r["cd_acctit"]) == "81300" and NAMES.get(str(r["da_date"])) == st(r.get("nm_trade"))   # 적요는 2026-12-25 다른 작업이 "거래처 경조사비 지급(조정)" 으로 바꿈 → 통장 적요 = 거래처명으로 찾음
SKIP = {"cd_trade", "nm_trade", "no_biz", "nm_item", "nm_bizcond", "sa_addr", "ty_mark", "user_id", "__rowId"}
snap = lambda G: [{k: str(v) for k, v in r.items() if not k.startswith(("dt_", "id_")) and (k not in SKIP or not hit(r))} for r in G]
snap2 = lambda G: [{k: v for k, v in r.items() if k not in ("ty_mark", "user_id")} for r in snap(G)]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    sa = W.open_slip(c); sa.bring_to_front(); q = lambda: W.show_period(sa, "1214", "1215")
    G = q(); h = [i for i, r in enumerate(G) if hit(r)]; s0 = snap2(G)
    for i in h: print(i, G[i]["da_date"], G[i]["ty_gubn"], repr(st(G[i].get("cd_trade"))), G[i].get("nm_trade"), "/", G[i]["nm_remark"])
    if len(h) != 2: raise SystemExit(f"대상 {len(h)}줄 — 멈춤")
    if "--apply" not in sys.argv: raise SystemExit("미리보기 끝")
    for i in h:
        if st(G[i].get("cd_trade")): continue
        name = NAMES[str(G[i]["da_date"])]
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(800)
        sa.keyboard.insert_text(name); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
        t = sa.locator(DLG).all_inner_texts()
        if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == name):
            sa.screenshot(path=os.path.join(H, "biz2_stop.png")); print("예상과 다른 창", [s[:200] for s in t])
            if len(t) == 1 and sa.locator(DLG).get_by_role("button", name="취소(esc)").count() == 1: sa.locator(DLG).get_by_role("button", name="취소(esc)").click()
            sa.evaluate("()=>{try{Grids.getActiveGrid().cancel()}catch(e){}}"); raise SystemExit("멈춤")
        sa.locator(DLG).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
        print("등록 뒤 창", [s[:120] for s in sa.locator(DLG).all_inner_texts()]); G = q()
        for j, (x, y) in enumerate(zip(s0, snap2(G))):
            if x != y: print("다른 칸", j, {k: (x.get(k), y.get(k)) for k in set(x) | set(y) if x.get(k) != y.get(k)})
        if [j for j, r in enumerate(G) if hit(r)] != h or snap2(G) != s0 or not st(G[i].get("cd_trade")) or st(G[i].get("nm_trade")) != name:
            sa.screenshot(path=os.path.join(H, "biz2_stop.png")); raise SystemExit(f"{i} 넣은 뒤 다름 {G[i].get('cd_trade')!r} {G[i].get('nm_trade')!r} — 멈춤")
    print("두 전표 줄", *[[r.get(k) for k in ("da_date", "no_acct", "ty_gubn", "cd_acctit", "cd_trade", "nm_trade", "nm_remark", "mn_bungae1", "mn_bungae2", "cd_dept")] for r in G if any(r["no_acct"] == G[i]["no_acct"] and r["da_date"] == G[i]["da_date"] for i in h)], sep="\n  ")
    print("결과", [(G[i]["da_date"], G[i]["cd_trade"], G[i]["nm_trade"], G[i]["nm_remark"]) for i in h], "나머지 그대로", snap2(G) == s0)
print(f"{time.time()-t0:.0f}초")
