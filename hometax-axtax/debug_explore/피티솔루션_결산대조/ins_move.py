# 매입매출전표에 있는 보험료 카드 2건(지금 58.카면) 삭제 → 카드 화면 '삭제' 줄 유형 3(일반) → 재전송 → 일반전표 대조. kagwa_fix.py 를 58 두 건만으로 좁힌 것(2026-12-24)
#   python -I ins_move.py 피티솔루션 2 [--apply]   대상 = 전_피티솔루션.json
import sys, os, re, json, collections
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_card_sales_axtax as M, wehago_research_salary_axtax as W
A, S = M.A, M.S
sys.stdout.reconfigure(encoding="utf-8")
FIRM, CNT, APPLY = sys.argv[1], int(sys.argv[2]), "--apply" in sys.argv
W.FIRM = FIRM; S.YEAR = 2026; MON = 11
HERE = os.path.dirname(os.path.abspath(__file__))
BK = r"C:\hometax-axtax\백업\피티솔루션_보험료일반전표_20261224"; os.makedirs(BK, exist_ok=True)
KEYF, SRCF = os.path.join(BK, f"{FIRM}_삭제줄.json"), os.path.join(BK, f"{FIRM}_카과전표.json")
A.CC_STATES = set(A.CC_STATES) | {"삭제"}
sig = lambda da, tot, nm: (str(da), int(float(tot)), re.sub(r"\s", "", nm or ""))


def rows_of(sc):
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(500)
    return sc.evaluate(A.CC_ROWS) or []


def requery(sc):
    sc.bring_to_front(); sc.wait_for_timeout(800)   # 뒤에 있는 탭은 클릭·그리기가 멈춤
    sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
    return rows_of(sc)


with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1: raise SystemExit("위하고 메인 탭이 하나가 아님")
    old = json.load(open(os.path.join(HERE, f"전_{FIRM}.json"), encoding="utf-8")).values(); old = list(old)   # 수정 전 전표+분개(kagwa_read.py)
    if len(old) != CNT: raise SystemExit("미리 읽은 건수와 다름 — 멈춤")
    want = collections.Counter(sig(x["row"]["da_date"], x["row"]["mn_sum"], x["row"]["nm_trade"]) for x in old)
    resume = os.path.exists(KEYF)
    sa = A.open_smarta(ctx, main[0], W.biz_no(), FIRM); sc = None
    try:
        texts = [A.parse_card(t)[:2] for t in (A.survey(sa) and sa.locator("a.data_svc_card").all_inner_texts())]
        k = [i for i, t in enumerate(texts) if t == ("신용카드(국세청)", "매입")]
        if len(k) != 1: raise SystemExit(f"신용카드(국세청)매입 카드 {len(k)}개 — 멈춤")
        with ctx.expect_page(timeout=20000) as np: sa.locator("a.data_svc_card").nth(k[0]).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        sc.bring_to_front()
        A.cc_prepare(sc, "매입", "1101")
        rows = rows_of(sc)
        print("카드 화면", len(rows), "줄, 상태", dict(collections.Counter(r["st"] for r in rows)), "유형(확정)", dict(collections.Counter(r["mth"] for r in rows if r["st"] == "2")))
        gen = lambda: (sa.bring_to_front(), sa.evaluate("()=>{location.hash=location.hash.replace(/SABK\\d{4}/,'SABK0102')}"), sa.wait_for_timeout(6000), W.show_period(sa, "1101", "1130"))[-1]
        gk = lambda g: (str(g["da_date"]), str(g.get("ty_gubn")), g["cd_acctit"], (g.get("cd_trade") or "").strip(), (g.get("nm_remark") or "").strip(), int(float(g.get("mn_bungae1") or 0)), int(float(g.get("mn_bungae2") or 0)))
        hit = [r for r in rows if r["st"] == ("6" if resume else "2") and (resume or r["mth"] == "57") and sig(r["da"], r["total"], r["nm"]) in want]
        same = collections.Counter(sig(r["da"], r["total"], r["nm"]) for r in hit)
        print("짝", "맞음" if same == want else f"★다름 {len(hit)}/{CNT}")
        for r in hit:
            tw = [x for x in rows if x["key"] != r["key"] and x["da"] == r["da"] and x["total"] == r["total"]]
            print("  ", r["da"], r["nm"], r["biz"], r["cate"], "차변", r["cha"], "대변", r["dae"], "공제", r["gj"], "같은날 같은금액 다른줄", len(tw))
        if same != want: raise SystemExit("짝이 달라 멈춤")
        if not APPLY: raise SystemExit("읽기만 — 끝")
        keys = {r["key"] for r in hit}; info = {r["key"]: r for r in hit}
        if not resume:
            M.open_sabk(sa); cur = [r for r in M.sabk_month(sa, MON)[0] if str(r["ty_mth2"]) == "58"]
            if collections.Counter(sig(r["da_date"], r["mn_sum"], r["nm_trade"]) for r in cur) != want: raise SystemExit("지금 카과 전표가 미리 읽은 것과 다르거나 손댄 흔적 — 멈춤")
            g0 = gen(); json.dump(g0, open(os.path.join(BK, "일반전표_11월_전.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str); print("일반전표 11월", len(g0), "줄")
            M.open_sabk(sa); json.dump(M.sabk_month(sa, MON)[0], open(os.path.join(BK, "매입매출_11월_전.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
            json.dump(old, open(SRCF, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            json.dump(sorted(keys), open(KEYF, "w", encoding="utf-8"))
            print("백업", SRCF)
            M.delete_month(sa, MON, {M.skey(r) for r in cur})
            aft = M.sabk_month(sa, MON)[0]; bef = json.load(open(os.path.join(BK, "매입매출_11월_전.json"), encoding="utf-8"))
            sq = lambda X: {str(x.get("sq_acttax1")): (x.get("no_acct"), str(x["ty_mth2"]), str(x["mn_mnam"]), str(x["mn_vat"]), x.get("cd_trade")) for x in X}
            gone = {str(x["sq_acttax1"]) for x in cur}; b0, a0 = sq(bef), sq(aft)
            if set(b0) - set(a0) != gone or set(a0) - set(b0): raise SystemExit("지워진 줄이 대상 2건과 다름 — 멈춤")
            if [q for q in a0 if a0[q][1:] != b0[q][1:]]: raise SystemExit("다른 매입매출 줄이 바뀜 — 멈춤")
            print("매입매출전표 카과 삭제 확인", len(cur), flush=True)
            rows = requery(sc)
        now = {r["key"]: r for r in rows if r["key"] in keys}
        if len(now) != CNT or any(r["st"] != "6" for r in now.values()): raise SystemExit(f"카드 화면 상태가 '삭제'가 아님 {[r['st'] for r in now.values()]} — 멈춤(백업 있음)")
        for key in sorted(keys):
            for t in range(4):   # 스크롤이 늦으면 click_cell 이 쓰기 전에 Fail → 그리드를 다시 잡고 재시도
                if sc.evaluate(A.ROW_VAL, [key, "ty_mth2"]) == "3": break
                try: A.bank_cell(sc, key, "ty_mth2", "3", grid="GRID_TOP")
                except A.Fail as e:
                    if "대상 줄이 아님" not in str(e) or t == 3: raise
                    rows_of(sc); sc.wait_for_timeout(1500)
        now = {r["key"]: r for r in rows_of(sc) if r["key"] in keys}
        bad = [r["nm"] for r in now.values() if r["mth"] != "3" or r["chacd"] != info[r["key"]]["chacd"] or r["daecd"] != info[r["key"]]["daecd"] or r["total"] != info[r["key"]]["total"]]
        if bad: sc.screenshot(path=os.path.join(HERE, "카과_유형.png")); raise SystemExit(f"유형·계정·금액이 기대와 다름 {bad} — 보내지 않고 멈춤")
        print("유형 3(일반) 확인", len(now), flush=True)
        n, dup = M.send_deleted(sc, sorted(keys))
        fin = {r["key"]: r for r in rows_of(sc) if r["key"] in keys}
        print("재전송", n, "중복전표", dup, "상태", [(r["st"], r["mth"]) for r in fin.values()])
        g1 = gen(); g0 = json.load(open(os.path.join(BK, "일반전표_11월_전.json"), encoding="utf-8")); B, C = collections.Counter(map(gk, g0)), collections.Counter(map(gk, g1))
        print("일반전표", len(g0), "→", len(g1), "| 없어진 줄", sum((B - C).values()), "| 새 줄"); [print("   ", x, v) for x, v in sorted((C - B).items())]
        if not dup and all(r["st"] == "2" and r["mth"] == "3" for r in fin.values()): os.rename(KEYF, KEYF + ".done")
    except (Exception, SystemExit) as e:
        if sc and "읽기만" not in str(e):
            print("멈춘 까닭:", type(e).__name__, str(e)[:300], flush=True)
            try: sc.bring_to_front(); sc.screenshot(path=os.path.join(HERE, "카과_멈춤.png"), timeout=8000)
            except Exception: print("(화면 사진 실패)")
        raise
    finally:
        if sc: sc.close()
        sa.close()
