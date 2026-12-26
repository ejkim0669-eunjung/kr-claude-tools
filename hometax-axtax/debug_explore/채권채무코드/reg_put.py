# ★쓰기: 거래처를 새로 등록하며 빈 줄에 넣기 — 이름마다 첫 줄은 거래처 칸에 이름 → '거래처등록' 창 등록(tab), 재조회로 새 코드 확인, 나머지 줄은 그 코드.
#   python -I reg_put.py 번호 "거래처이름=날짜:전표,날짜:전표" ["이름2=…"] [--apply]   (없으면 미리보기, 브라우저 안 씀)  줄은 plan_NNN.json 의 빈 줄만. ★새 등록은 사용자 승인 뒤에만.
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_trade_code_from_axtax as F   # V.OUTDIR 을 전체빈줄 로 맞춰 줌
V, T, B = F.V, F.T, F.B
import wehago_research_salary_axtax as W
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
args = [x for x in sys.argv[1:] if x != "--apply"]; no = int(args[0]); tag = f"{no:03d}"
pf = os.path.join(V.OUTDIR, f"plan_{tag}.json"); P = json.load(open(pf, encoding="utf-8")); have = F.registered(tag); items = []
if not have: raise SystemExit("거래처등록을 먼저 읽을 것(trade_master.py)")
for a in args[1:]:
    name, ks = a.rsplit("=", 1)
    if T.key(name) in {T.key(n) for n in have.values()}: raise SystemExit(f"{name} 은 이미 등록됨 — --put 으로")
    for k in ks.split(","):
        hit = [o for o in P if f"{o['date']}:{o['no']}" == k and not o.get("결과")]
        if len(hit) != 1: raise SystemExit(f"{k}: 빈 줄 {len(hit)}개 — 멈춤")
        items.append({**hit[0], "code": None, "이름": name})
for o in items: print(o["date"], o["no"], o["acct"], o["remark"], "→", o["이름"])
if "--apply" not in sys.argv: raise SystemExit("미리보기 끝")
real, got = T.apply_all, {}

def type_name(sa, i, name):
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(800)
    if sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' && e.type !== 'password' ? e.value.trim() : null; }") != "":
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); raise W.Stop("편집칸이 빈칸이 아님")
    sa.keyboard.insert_text(name); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(DLG).all_inner_texts()
    if len(t) == 1 and "거래처등록" in t[0] and T.key(t[0].split("거래처명")[-1].split("취소")[0]) == T.key(name):
        sa.locator(DLG).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
        if sa.locator(DLG).count(): raise W.Stop("등록 뒤에도 창이 있음")
        return
    sa.screenshot(path=os.path.join(V.OUTDIR, "..", "reg_put_stop.png")); print("예상과 다른 창", [x[:200] for x in t])
    if len(t) == 1 and sa.locator(DLG).get_by_role("button", name="취소(esc)").count() == 1: sa.locator(DLG).get_by_role("button", name="취소(esc)").click()
    sa.evaluate("() => { try { Grids.getActiveGrid().cancel() } catch (e) {} }"); raise W.Stop("거래처등록 창이 아님")

def apply_all(sa, rows, its, last, log, on_done):
    rest = []
    for t in its:
        if t["이름"] in got: rest.append(t); continue
        i = T.find_pos(rows, [t])[0]; type_name(sa, i, t["이름"]); on_done(t)
        rows = W.show_period(sa, "0101", f"{last:04d}"); r = rows[i]; c = T.code10(r.get("cd_trade"))
        if not (r["da_date"] == t["date"] and r["no_acct"] == t["no"] and T.key(r.get("nm_trade")) == T.key(t["이름"]) and c and c not in have):
            raise W.Stop(f"{t['date']} {t['no']} 재조회 다름: {c!r} {r.get('nm_trade')!r}")
        got[t["이름"]] = c; print("새 등록", c, t["이름"], flush=True)
    for t in its: t["code"] = got[t["이름"]]
    if rest: real(sa, rows, rest, last, log, on_done)

T.apply_all = apply_all
no_, sfx, name, biz, f = next(B.entries(B.load_targets(B.parse_rows(str(no)))))
V.run([(no_, sfx, name, biz, json.load(open(f, encoding="utf-8")), items)])
P = json.load(open(pf, encoding="utf-8"))   # 새 코드·이름을 계획 파일에(엑셀용)
for o in P:
    for t in items:
        if t["code"] and all(o[k] == t[k] for k in ("date", "no", "acct", "gubn", "remark", "amt")): o.update(code=t["code"], 이름=t["이름"], 상태="사람지정", 근거="새로 등록한 거래처(사용자 승인)")
json.dump(P, open(pf, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
