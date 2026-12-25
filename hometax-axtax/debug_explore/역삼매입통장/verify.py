"""전송 뒤 계정별원장(SABK0107, 읽기만) ↔ plan_card·plan_cash·통장 1줄: 날짜·계정·금액(카과=공급가액, 일반=합계)·적요·카과 여부. 비용 계정 차변 + 26200 미지급비용."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
won = lambda v: int(float(v or 0)); C = collections.Counter
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    T = [x for x in c.pages if "SABK0107" in x.url and Y.tab_title_ok(x.title())]   # 다른 세션이 같은 크롬을 쓸 수 있어 앞으로 안 가져옴
    if len(T) != 1 or au.is_login(T[0]): raise SystemExit(f"본점 원장 탭 {len(T)}개")
    sa = T[0]; sa.wait_for_timeout(1500); sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000); sa.mouse.move(400, 600); sa.mouse.wheel(0, -9000); sa.wait_for_timeout(500)
    J = lambda n: json.load(open(os.path.join(H, n + ".json"), encoding="utf-8"))
    card = {f"{r['da_sbook']}-{r['sq_sbook']}": r for r in J("card")}; PC, PH = J("plan_card"), J("plan_cash"); led = {}
    for code in sorted({v["cha"] for v in [*PC.values(), *PH.values()]} | {"26200", "10800", "11200", "12000"}):   # 26200 이 가장 위
        got = []; h = lambda r: got.append(r) if "jungi_slip" in r.url else None; sa.on("response", h)
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code[:3]}\s*$")).locator("visible=true")
        for _ in range(40):   # 계정 목록은 보이는 줄만 있음 → 아래로 내리며 찾음(코드 작은 순서라 되돌아갈 일 없음)
            if cell.count(): break
            sa.mouse.move(400, 600); sa.mouse.wheel(0, 250); sa.wait_for_timeout(350)
        if not cell.count(): raise SystemExit(f"{code} 계정이 목록에 없음 — 읽기 실패")
        cell.first.click(); sa.wait_for_timeout(3500)
        sa.remove_listener("response", h)
        R = [r for r in (got[-1].json() if got else []) if r.get("da_date_all")]
        led[code] = R; print(code, len(R), {str(r.get("cd_acctit")) for r in R}, flush=True)
json.dump(led, open(os.path.join(H, "led.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
json.dump({a[:3]: led.pop(a) for a in ("10800", "11200", "12000")}, open(r"C:\hometax-axtax\debug_explore\역삼매출부서\ledger.json", "w", encoding="utf-8"), ensure_ascii=False, default=str)
is57 = lambda r: str(r.get("ty_mth2") or "") not in ("", "0", "None")
have = C((str(r["da_date_all"]), a, won(r["mn_bungae_cha"]), is57(r)) for a, R in led.items() for r in R)
want = C()
for k, v in PC.items(): want[(k[:8], v["cha"], v["total"] - (won(card[k]["mn_vat"]) if v["mth"] == "57" else 0), v["mth"] == "57")] += 1
for k, v in PH.items(): want[(k[:8], v["cha"], v["total"], False)] += 1
miss = want - have; print("비용 줄 계획", sum(want.values()), "원장에 없는 줄", sum(miss.values()), list(miss)[:6])
dup = {k: (have[k], n) for k, n in want.items() if have[k] != n}; print("원장에 같은 날·계정·금액이 더 있는 것(이중 확인)", {(k[0], k[1]): v for k, v in dup.items()} if len(dup) < 30 else len(dup))
cr = C((str(r["da_date_all"]), won(r["mn_bungae_dae"])) for r in led["26200"]); w2 = C((k[:8], v["total"]) for k, v in [*PC.items(), *PH.items()])
print("미지급비용 대변 계획", sum(w2.values()), "없는 줄", sum((w2 - cr).values()))
print("12/22 통장 미지급비용 차변", [(r["nm_trade"], r["nm_remark"]) for r in led["26200"] if str(r["da_date_all"]) == "20261222" and won(r["mn_bungae_cha"]) == next(iter(PH.values()))["total"]])
print(f"{time.time()-t0:.0f}초")
