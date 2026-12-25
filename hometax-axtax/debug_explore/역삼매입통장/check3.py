"""본점 통장: ① 체크카드 '제외' 5줄(12/22·12/24) → 확정가능(1) → 전송 ② 일반전표에서 접대비 12/14·12/15 거래처명·적요 보기. [--apply](★쓰기는 ①만).
상태 칸(ty_jungstat)에 1 을 넣음(au.bank_exclude 가 3 을 넣는 것과 같은 칸). 바뀐 줄이 정확히 그 줄들이 아니면 안 보냄."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
KEYS = ["20261222-4315", "20261222-4316", "20261222-4317", "20261224-4322", "20261224-4325"]; W.firm_tab = Y.firm_tab
key = lambda r: f"{r['da_sbook']}-{r['sq_sbook']}"; won = lambda v: int(float(v or 0))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    sa = W.open_slip(c); sa.bring_to_front(); G = W.show_period(sa, "1201", "1231")
    see = lambda G, t: [(r["da_date"], r["ty_gubn"], r["cd_acctit"], r.get("cd_trade"), r.get("nm_trade"), r.get("nm_remark"), won(r.get("mn_bungae1")) or won(r.get("mn_bungae2"))) for r in G if t(r)]
    print("접대비 전표", *see(G, lambda r: "미래김을령" in (r.get("nm_remark") or "") or "황대철" in (r.get("nm_remark") or "")), sep="\n  ")
    print("이전 접대비 줄(12월)", *see(G, lambda r: str(r["cd_acctit"]) == "81300")[:6], sep="\n  ")
    print("12/22 전표", *see(G, lambda r: str(r["da_date"]) == "20261222"), sep="\n  ")
    sa.evaluate("()=>{location.hash=location.hash.replace('SABK0102','SAAC0107')}"); sa.wait_for_timeout(8000)
    if "1. 은행" not in re.sub(r"\s+", " ", sa.locator("body").inner_text()): sa.screenshot(path=os.path.join(H, "c3_stop.png")); raise SystemExit("구분 1.은행 아님 — 멈춤")
    R = {key(r): r for r in bank(sa)}; print("통장", len(R), collections.Counter(str(r["ty_jungstat"]) for r in R.values()), [(k, R[k]["ty_jungstat"], R[k]["cd_trade"], R[k]["nm_sang_acctit"]) for k in KEYS])
    if "--apply" not in sys.argv: raise SystemExit("미리보기 끝")
    other = {k for k, r in R.items() if str(r["ty_jungstat"]) in ("1", "4", "5")}; print("건드리지 않을 다른 미전송 줄", len(other))
    for k in KEYS:
        if (str(R[k]["ty_jungstat"]), R[k]["cd_trade"], R[k]["nm_sang_acctit"]) != ("3", "0000000332", "미지급비용"): raise SystemExit("줄 값이 예상과 다름 — 멈춤")
        print(k, "상태 1", au.bank_cell(sa, k, "ty_jungstat", "1"))
    N = {key(r): r for r in bank(sa)}; ch = {k: str(N[k]["ty_jungstat"]) for k in N if str(N[k]["ty_jungstat"]) != str(R[k]["ty_jungstat"])}; print("바뀐 줄", ch)
    if ch != {k: "1" for k in KEYS} or any(N[k]["cd_trade"] != R[k]["cd_trade"] or N[k]["nm_sang_acctit"] != R[k]["nm_sang_acctit"] for k in N): sa.screenshot(path=os.path.join(H, "c3_stop.png")); raise SystemExit("바뀐 줄이 예상과 아님 — 안 보냄")
    print(au.send_bank_tab(sa, 0, "가능", "1", other, True)); E = bank(sa); save("bank", [x for x in E if x.get("da_sbook")]); print({k: r["ty_jungstat"] for r in E if (k := key(r)) in KEYS}, "다른 줄 그대로", all(str(r["ty_jungstat"]) == str(R[key(r)]["ty_jungstat"]) for r in E if key(r) in other))
    G0 = collections.Counter(map(str, see(G, lambda r: True))); G1 = W.show_period(W.open_slip(c), "1201", "1231"); n = collections.Counter(map(str, see(G1, lambda r: True)))
    print("일반전표 새 줄", *(n - G0), sep="\n  "); print("없어진 줄", sum((G0 - n).values()))
print(f"{time.time()-t0:.0f}초")
