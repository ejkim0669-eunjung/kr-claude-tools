"""본점 신용카드·현금영수증 매입 미전송 줄 → 이전 달 이력대로 유형(57 카과/3 일반)·차변·품명(·현금은 대변 미지급비용) 고쳐 전송.
인자: card|cash [--apply](★쓰기·전송). 없으면 미리보기. 기준 = card.json/cash.json(read2.py) — 먼저 새로 읽을 것. 탭은 스스로 열고 닫음.
전송 직전에 모든 줄이 계획과 같은지 다시 읽어 하나라도 다르면 안 보내고 멈춤."""
import sys, json, re, collections
sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
ACC = {"복리후생비": "81100", "소모품비": "83000", "차량유지비": "82200", "여비교통비": "81200", "지급수수료": "83100", "사무용품비": "82900", "통신비": "81400"}
# 이력 없는 가맹점: 업종이 같은 이력 줄대로(음식점·휴게소=카과 복리후생비, 편의점=카과 소모품비, 주유소=일반 차량유지비, 결제대행=카과). 호텔은 업무 규칙대로 일반 여비교통비.
NEW = [("이니시스", "57", "소모품비"), ("헥토파이낸셜", "57", "지급수수료"), ("코리아세븐|GS\\)25", "57", "소모품비"), ("주유소", "3", "차량유지비"), ("글래드 호텔", "3", "여비교통비"),
       ("오피스디포", "57", "사무용품비"), ("태성산업", "57", "소모품비"), ("케이알산업|대보에이에스|서산\\(목포\\)휴게소|호명관광", "57", "복리후생비")]
def plan_card():
    R = json.load(open(os.path.join(H, "card.json"), encoding="utf-8")); D = [r for r in R if r["ty_jungstat"] == "2"]
    codes = collections.defaultdict(collections.Counter)
    for r in R: codes[re.sub(r"^\(.\)", "", r["nm_acctit_cha"])][r.get("cd_acctit_cha")] += 1
    for n, c in ACC.items():
        if codes[n] and c not in codes[n]: raise SystemExit(f"계정코드 {n} {c} ≠ 화면 {codes[n]}")
    b = lambda r: re.sub(r"\D", "", r.get("bisocial_no") or "") or r["nm_trade"].strip()
    P = {}
    for r in R:
        if r["ty_jungstat"] not in ("1", "5"): continue
        h = [x for x in D if b(x) == b(r)] or [x for x in D if x["nm_trade"].strip() == r["nm_trade"].strip()]
        if h: (m, a), why = collections.Counter((x["ty_mth2"], x["cd_acctit_cha"]) for x in h).most_common(1)[0][0], "이력"
        else:
            z = next((z for z in NEW if re.search(z[0], r["nm_trade"])), None)
            if not z and re.search("음식", r.get("bizcond") or ""): z = ("", "57", "복리후생비")
            if not z: raise SystemExit("기준 없음 " + r["nm_trade"])
            m, a, why = z[1], ACC[z[2]], "업종"
        if m == "57" and (not int(float(r["mn_vat"] or 0)) or re.search("간이|면세", r["_biz"])): raise SystemExit("부가세 0·간이·면세인데 카과 " + r["nm_trade"])
        P[f"{r['da_sbook']}-{r['sq_sbook']}"] = {"nm": r["nm_trade"].strip(), "total": int(float(r["mn_total"])), "m0": r["ty_mth2"], "a0": r["nm_acctit_cha"], "mth": m, "cha": a, "dae": "26200", "remark": r["nm_trade"].strip(), "why": why}
    return P
def plan_cash():
    R = json.load(open(os.path.join(H, "cash.json"), encoding="utf-8")); P = {}
    for r in R:
        if r["ty_jungstat"] not in ("1", "5"): continue
        h = [x for x in R if x["ty_jungstat"] == "2" and x["nm_trade"] == r["nm_trade"]]
        if not h: raise SystemExit("기준 없음 " + r["nm_trade"])
        (m, a, d), _ = collections.Counter((x["ty_mth2"], x["cd_acctit_cha"], x["cd_acctit_dae"]) for x in h).most_common(1)[0]
        P[f"{r['da_sbook']}-{r['sq_sbook']}"] = {"nm": r["nm_trade"].strip(), "total": int(float(r["mn_total"])), "m0": r["ty_mth2"], "a0": r["nm_acctit_cha"], "mth": m, "cha": a, "dae": d, "remark": r["nm_remark"].strip(), "why": "이력"}
    return P
if __name__ == "__main__":
    kind, apply = sys.argv[1], "--apply" in sys.argv; P = plan_card() if kind == "card" else plan_cash()
    json.dump(P, open(os.path.join(H, f"plan_{kind}.json"), "w", encoding="utf-8"), ensure_ascii=False)
    print(kind, len(P), collections.Counter((v["why"], v["m0"] + "→" + v["mth"]) for v in P.values()), collections.Counter((v["mth"], v["cha"]) for v in P.values()))
    F = [("mth", "ty_mth2", "mth"), ("chacd", "nm_acctit_cha", "cha"), ("daecd", "nm_acctit_dae", "dae"), ("remark", "nm_remark", "remark")]
    def myplan(rows, item, side, since, sales=None):
        todo = [r for r in rows if r["st"] in ("1", "5")]
        if {(r["key"], r["total"]) for r in todo} != {(k, v["total"]) for k, v in P.items()}: raise au.Fail("화면의 미전송 줄이 계획과 다름 — read2.py 다시")
        return todo, [(r["key"], col, P[r["key"]][w]) for r in todo for f, col, w in F if r[f].strip() != P[r["key"]][w]]
    au.plan_cardcash = myplan; send0 = au.send_checked
    def guarded(sc, fix_ok=True):
        now = {r["key"]: r for r in sc.evaluate(au.CC_ROWS) or []}
        bad = [(k, now[k]["nm"], [now[k][f] for f, _, _ in F]) for k, v in P.items() if now[k]["st"] != "2" and (now[k]["st"] != "1" or any(now[k][f].strip() != v[w] for f, _, w in F))]
        if bad: raise au.Fail(f"계획과 다른 줄 {len(bad)} — 안 보냄 {bad[:5]}")
        print("전송 전 대조", len(P), "줄 모두 같음", flush=True)
        return send0(sc, fix_ok=False)   # 오류검증 창이 뜨면 고치지 말고 멈춤
    au.send_checked = guarded; bulk0 = au.bulk_set
    def bulk(sc, col, val, keys):   # 건수가 많으면 완료 창이 늦게 떠 표를 가림(2026-12-25 91줄) → 기다려 닫고 다시 셈
        try: return bulk0(sc, col, val, keys)
        except au.Fail: raise
        except Exception as e:
            if "Timeout" not in type(e).__name__: raise
            for _ in range(60):
                if not sc.locator(".WSC_LUXFCircularProgress:visible").count(): break
                sc.wait_for_timeout(1000)
            sc.screenshot(path=os.path.join(H, "bulk_late.png"))
            print("늦은 창:", au.click_dialog(sc, r"^\s*확인\s*$", must="일괄변경")[:70], flush=True); sc.wait_for_timeout(1000)
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
            return sum(sc.evaluate(au.ROW_VAL, [k, au.EDIT_FIELD[col]]) != str(val) for k in keys)
    au.bulk_set = bulk
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
        for x in c.pages:   # read.py 가 연 같은 화면 탭은 닫음(내가 연 것)
            if ("SAAC0105" if kind == "card" else "SAAC0106") in x.url and Y.tab_title_ok(x.title()): x.close()
        S = [x for x in c.pages if Y.tab_title_ok(x.title()) and x.title().startswith("메인화면")]
        if len(S) != 1: raise SystemExit(f"본점 메인화면 탭 {len(S)}")
        S[0].bring_to_front(); au.survey(S[0])
        print(au.send_cardcash(c, S[0], 0, "세무법인 역삼", "신용카드(국세청)" if kind == "card" else "현금영수증", "매입", "0701", apply))
    print(f"{time.time()-t0:.0f}초")
