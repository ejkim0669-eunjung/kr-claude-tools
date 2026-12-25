"""본점 통장 12/24 6줄: 축의금 2줄 = 거래처등록(이름=적요)·접대비 81300, 입금 4줄은 그대로 → 전송 → 일반전표 새 줄 확인. [--apply](★쓰기). 미전송 줄이 이 6줄이 아니면 멈춤. 부서는 뒤에 dept6.py."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
W.firm_tab = Y.firm_tab; DLG = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
WED = {"20261224-4320": "국민강신성딸결혼", "20261224-4321": "국민정만옥아들결혼"}
IN = {"20261224-4318": ("177", "외상매출금"), "20261224-4319": ("177", "외상매출금"), "20261224-4323": ("98006", "기타제예금"), "20261224-4324": ("102", "외상매출금")}
key = lambda r: f"{r['da_sbook']}-{r['sq_sbook']}"; won = lambda v: int(float(v or 0)); z = lambda v: str(v or "").strip().lstrip("0")
val = lambda s, k, f: s.evaluate(au.ROW_VAL, [k, f])
see = lambda G: collections.Counter(str((r["da_date"], str(r["ty_gubn"]), str(r["cd_acctit"]), z(r.get("cd_trade")), r.get("nm_trade"), r.get("nm_remark"), won(r.get("mn_bungae1")) or won(r.get("mn_bungae2")))) for r in G if r.get("da_date"))
def stop(s, m): s.screenshot(path=os.path.join(H, "send6_stop.png")); raise SystemExit(m + " — 멈춤(안 보냄)")
def go_bank(sa):
    if "SAAC0107" not in sa.url: sa.evaluate("()=>{location.hash=location.hash.replace(/S[A-Z]{3}\\d{4}/,'SAAC0107')}"); sa.wait_for_timeout(8000)
def reg(s, k, name):
    if au.click_cell(s, k, "cd_trade", "oneTopRight") is None: stop(s, "줄 못 찾음")
    s.evaluate("()=>Grids.getActiveGrid().showEditor()"); s.wait_for_timeout(400); s.keyboard.insert_text(name); s.wait_for_timeout(1200); s.keyboard.press("Enter"); s.wait_for_timeout(2500)
    t = s.locator(DLG).all_inner_texts(); print("  창", [re.sub(r"\s+", " ", x)[:120] for x in t])
    if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == name): stop(s, "거래처등록 창이 예상과 다름(창은 그대로 둠)")
    s.locator(DLG).get_by_role("button", name="등록(tab)").click(); s.wait_for_timeout(2500)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    sa = W.open_slip(c); sa.bring_to_front(); G0 = see(W.show_period(sa, "1201", "1231")); go_bank(sa)
    R = {key(r): r for r in bank(sa)}; open_ = {k for k, r in R.items() if str(r["ty_jungstat"]) in ("1", "4", "5")}
    if open_ != set(WED) | set(IN): stop(sa, f"미전송 줄이 다름 {sorted(open_)}")
    for k, (t, a) in IN.items():
        if (z(R[k]["cd_trade"]), R[k]["nm_sang_acctit"], str(R[k]["ty_jungstat"])) != (t, a, "1"): stop(sa, f"{k} 값이 다름")
    for k, n in WED.items():
        if R[k]["nm_good"].strip() != n: stop(sa, f"{k} 적요가 다름")
    print("미전송 6줄 확인")
    if "--apply" not in sys.argv: raise SystemExit("미리보기 끝")
    for k, n in WED.items():
        if not z(val(sa, k, "cd_trade")): reg(sa, k, n)
        if val(sa, k, "cd_sang_acctit") != "81300": print("  계정", au.bank_cell(sa, k, "nm_sang_acctit", "813"))
        print(k, [val(sa, k, f) for f in ("cd_trade", "nm_trade", "cd_sang_acctit", "nm_sang_acctit", "nm_good")], flush=True)
    N = {key(r): r for r in bank(sa)}
    for k, n in WED.items():
        r = N[k]
        if not z(r["cd_trade"]) or r["nm_trade"].strip() != n or r["nm_good"].strip() != n or r.get("cd_sang_acctit") != "81300" or str(r["ty_jungstat"]) != "1": stop(sa, f"{k} 다시 읽은 값이 다름 {[r.get(f) for f in ('cd_trade', 'nm_trade', 'nm_sang_acctit', 'ty_jungstat')]}")
    if {k for k, r in N.items() if str(r["ty_jungstat"]) == "1"} != open_ or any((z(N[k]["cd_trade"]), N[k]["nm_sang_acctit"]) != v for k, v in IN.items()): stop(sa, "보낼 줄이 6줄과 다름")
    print(au.send_bank_tab(sa, 0, "가능", "1", set(), True)); E = [r for r in bank(sa) if r.get("da_sbook")]; save("bank", E); print("6줄 상태", collections.Counter(str(r["ty_jungstat"]) for r in E if key(r) in open_))
    G1 = see(W.show_period(W.open_slip(c), "1201", "1231")); print("일반전표 새 줄", sum((G1 - G0).values()), *(G1 - G0), sep="\n  "); print("없어진 줄", sum((G0 - G1).values()))
print(f"{time.time()-t0:.0f}초")
