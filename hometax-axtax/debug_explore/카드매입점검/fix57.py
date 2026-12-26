# 카과(57)로 잘못 보낸 카드매입 → 매입매출전표 삭제 → 카드 화면 유형 3(필요하면 차변계정) → '삭제전표 포함' 재전송 → 일반전표 대조 (2026-12-25, 경상농산불공\kagwa_fix.py 를 여러 달·여러 회사로)
#   줄마다 to = 3(일반전표, 기본)·58(면세)·57(공제 그대로, 계정만). 58·57 은 매입매출전표로 다시 감. --max N = 앞 N줄만(시험)
#   python -I -u fix57.py 명단번호          : 읽기만(짝 확인)
#   python -I -u fix57.py 명단번호 --apply  : ★쓰기. 백업 뒤. 지운 뒤 멈추면 같은 명령이 이어서 보냄
import sys, os, re, json, collections
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_card_sales_axtax as M, wehago_research_salary_axtax as W
A, S = M.A, M.S; S.YEAR = 2026
sys.stdout.reconfigure(encoding="utf-8")
IDX, APPLY = int(sys.argv[1]), "--apply" in sys.argv
T = [t for t in json.load(open(os.path.join(HERE, "고칠줄.json"), encoding="utf-8")) if t["idx"] == IDX]
PROT = IDX in json.load(open(os.path.join(HERE, "신고회사.json")))
if not T or any(not ("20261001" if PROT else "20260701") <= t["da"] <= "20261130" for t in T): raise SystemExit("고칠 줄 없음 또는 신고 기간 줄이 섞임 — 멈춤")
BK = r"C:\hometax-axtax\백업\카드매입재전송_20261225"; os.makedirs(BK, exist_ok=True)
STATE = os.path.join(BK, f"{IDX}_삭제줄.json")
import glob
for f in glob.glob(os.path.join(BK, f"{IDX}_*수정전.json")):   # 끝난 줄은 빼고, 지난 백업은 'N차' 이름으로 남김
    d = f.replace("수정전.json", "삭제줄.json.done")
    if os.path.exists(d):
        ok = {t["key"] for t in json.load(open(f, encoding="utf-8"))["todo"]}; T = [t for t in T if t["key"] not in ok]
        if APPLY and "차_" not in f and not os.path.exists(STATE):
            n = len(glob.glob(os.path.join(BK, f"{IDX}_*차_수정전.json"))) + 1
            for x in ("수정전.json", "수정후_일반전표.json", "삭제줄.json.done"): os.rename(os.path.join(BK, f"{IDX}_{x}"), os.path.join(BK, f"{IDX}_{n}차_{x}"))
for t in T: t.setdefault("to", "3")
if "--to" in sys.argv: T = [t for t in T if t["to"] == sys.argv[sys.argv.index("--to") + 1]]
if "--max" in sys.argv: T = [t for t in T if sum((x["da"], x["total"], x["nm"]) == (t["da"], t["total"], t["nm"]) for x in T) == 1][:int(sys.argv[sys.argv.index("--max") + 1])]
if not T: raise SystemExit("고칠 줄이 남지 않음")
PAY = {"10300", "25300", "26200"}   # 체크카드 통장 출금 전표(미지급금/보통예금)는 비용 전표가 아니라 겹쳐도 됨 — 전례 33번 32건·18번 385건
A.CC_STATES = set(A.CC_STATES) | {"삭제"}
won = lambda v: int(float(v or 0)); clean = lambda s: re.sub(r"\s", "", s or "")
sig = lambda da, tot, nm: (str(da), won(tot), clean(nm))
if os.path.exists(STATE):
    keep_ = set(json.load(open(STATE, encoding="utf-8"))); T = [t for t in T if t["key"] in keep_]   # 이어서: 그때 지운 줄만
want = {t["key"]: t for t in T}; months = sorted({int(t["da"][4:6]) for t in T})
def others():
    import subprocess
    o = subprocess.run(["powershell", "-NoProfile", "-Command", "Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | ForEach-Object { \"$($_.ProcessId) $($_.CommandLine)\" }"], capture_output=True, text=True, errors="replace")
    if o.returncode: raise SystemExit("실행 중인 작업을 확인 못 함 — 멈춤")
    return [l for l in o.stdout.splitlines() if ".py" in l and l.split()[0] not in (str(os.getpid()), str(os.getppid())) and "server.py" not in l]   # 나를 부른 이어서.py 는 뺌
def rows_of(sc):
    sc.bring_to_front(); sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(500)
    return sc.evaluate(A.CC_ROWS) or []
def requery(sc):
    sc.bring_to_front(); sc.wait_for_timeout(800)
    A.cc_prepare(sc, "매입", f"{months[0]:02d}01")   # 조회 뒤 뜨는 안내 창(15번)까지 닫는 순서
    return rows_of(sc)
def cell(sc, key, col, val, chk):
    for t in range(4):
        if sc.evaluate(A.ROW_VAL, [key, chk]) == val: return
        try: A.bank_cell(sc, key, col, val, grid="GRID_TOP")
        except A.Fail as e:
            if "대상 줄이 아님" not in str(e) or t == 3: raise
            rows_of(sc); sc.wait_for_timeout(1500)
    if sc.evaluate(A.ROW_VAL, [key, chk]) != val: raise SystemExit(f"{col} 칸이 안 바뀜 — 멈춤")
def ledger(sa):
    if not re.search(r"[A-Z]{4}\d{4}", sa.evaluate("()=>location.hash")): M.open_sabk(sa)   # 메뉴 첫 화면이면 먼저 전표 화면으로
    m = re.search(r"[A-Z]{4}\d{4}", sa.evaluate("()=>location.hash"))
    sa.evaluate(f"()=>{{location.hash=location.hash.replace('{m.group(0)}','SABK0102')}}"); sa.wait_for_timeout(7000)
    return W.show_period(sa, f"{months[0]:02d}01", "1130")
gk = lambda g: (str(g["da_date"]), str(g.get("ty_gubn")), str(g["cd_acctit"]), clean(g.get("nm_trade")), won(g.get("mn_bungae1")), won(g.get("mn_bungae2")))
def sabk(sa): return {m: M.sabk_month(sa, m)[0] for m in months}
with sync_playwright() as p:
    if others(): raise SystemExit("다른 자동화가 도는 중 — 시작 안 함")
    ctx = p.chromium.connect_over_cdp(A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1: raise SystemExit("위하고 메인 탭이 하나가 아님")
    [(idx, kind, name, biz)] = A.load_targets({IDX})
    import importlib.util as U   # scan.py 의 회사 확인 함수만 가져옴(조회 본문은 실행 안 함)
    src = open(os.path.join(HERE, "scan.py"), encoding="utf-8").read(); ns = {"A": A}
    exec(src[src.index("def names_of"):src.index("def wait_quiet")], ns)
    sa = A.open_smarta(ctx, main[0], biz, name, idx); sc = None
    try:
        names = ns["names_of"](main[0], biz); ns["same_firm"](sa, names)
        cards = A.survey(sa); k = [i for i, c in enumerate(cards) if c[:2] == ("신용카드(국세청)", "매입") or list(c[:2]) == ["신용카드(국세청)", "매입"]]
        if len(k) != 1: raise SystemExit(f"신용카드(국세청)매입 카드 {len(k)}개 — 멈춤")
        with ctx.expect_page(timeout=20000) as np: sa.locator("a.data_svc_card").nth(k[0]).click()
        pg = np.value; pg.wait_for_load_state("domcontentloaded"); pg.wait_for_timeout(5000)
        if "SAAC0105" not in pg.url: raise SystemExit("창 엇갈림 — 카드 화면이 아닌 탭이 잡힘(다른 작업 탭일 수 있어 닫지 않음)")
        ns["same_firm"](pg, names); sc = pg; sc.bring_to_front()
        info = sc.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible, .WSC_LUXConfirm:visible").filter(has_text=re.compile("매입 신용카드 안내|비과세 항목으로 통합")).first
        ns["same_firm"](sc, names); A.cc_prepare(sc, "매입", f"{months[0]:02d}01")
        rows = rows_of(sc); resume = os.path.exists(STATE)
        hit = {r["key"]: r for r in rows if r["key"] in want}
        for key, t in want.items():
            r = hit.get(key)
            if not r or sig(r["da"], r["total"], r["nm"]) != sig(t["da"], t["total"], t["nm"]) or r["daecd"] != t["dae"]: raise SystemExit(f"카드 화면 줄이 목록과 다름 {key} — 멈춤")
            if not resume and (r["st"], r["mth"], r["chacd"]) != ("2", "57", t["cha"]): raise SystemExit(f"{key} 상태·유형·계정이 그사이 바뀜 {r['st'], r['mth'], r['chacd']} — 멈춤")
        twin = [key for key, r in hit.items() if any(x["key"] not in want and x["st"] == "2" and x["da"] == r["da"] and x["total"] == r["total"] and clean(x["nm"]) == clean(r["nm"]) for x in rows)]
        sa.bring_to_front(); gen0 = ledger(sa); M.open_sabk(sa); sab0 = sabk(sa)
        allr = [r for v in sab0.values() for r in v]
        touched = {sig(r["da_date"], r["mn_sum"], r["nm_trade"]) for r in allr if str(r["ty_mth2"]) == "57" and r.get("dt_modify")}
        if not resume:   # 중복전표가 될 수 있거나 사람이 손댄 줄은 빼고 나머지만
            skip = {t["key"]: ("사람이 손댐" if sig(t["da"], t["total"], t["nm"]) in touched else "같은 날 같은 금액") for t in T if t["key"] in twin
                    or sig(t["da"], t["total"], t["nm"]) in touched or any(gk(g)[0] == t["da"] and t["total"] in gk(g)[4:] and gk(g)[2] not in PAY and gk(g)[3] == clean(t["nm"]) for g in gen0)}
            json.dump(skip, open(os.path.join(HERE, f"건너뜀_{IDX}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            json.dump([[t["key"], t["nm"], [g for g in gen0 if gk(g)[0] == t["da"] and t["total"] in gk(g)[4:] and gk(g)[2] not in PAY and gk(g)[3] == clean(t["nm"])]] for t in T if t["key"] in skip], open(os.path.join(HERE, f"겹친전표_{IDX}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            print("건너뛴 줄", len(skip), dict(collections.Counter(skip.values())), flush=True)
            T = [t for t in T if t["key"] not in skip]; want = {t["key"]: t for t in T}; hit = {k2: r for k2, r in hit.items() if k2 in want}; twin = []
            if not T: raise SystemExit("고칠 줄이 남지 않음")
        tw = collections.Counter(sig(t["da"], t["total"], t["nm"]) for t in T)
        cur = [r for r in allr if str(r["ty_mth2"]) == "57" and sig(r["da_date"], r["mn_sum"], r["nm_trade"]) in tw]
        same_day = [t["key"] for t in T if any(gk(g)[0] == t["da"] and t["total"] in gk(g)[4:] and gk(g)[2] not in PAY and gk(g)[3] == clean(t["nm"]) for g in gen0)]
        print(IDX, "고칠 줄", len(T), "카드 화면 짝", len(hit), "매입매출전표 짝", len(cur), "| 같은날 같은금액: 카드", len(twin), "일반전표", len(same_day), "| 손댄 전표", sum(bool(r.get("dt_modify")) for r in cur), "| 일반전표", len(gen0), "줄", flush=True)
        if not resume:
            if collections.Counter(sig(r["da_date"], r["mn_sum"], r["nm_trade"]) for r in cur) != tw: raise SystemExit("매입매출전표 짝이 목록과 다름 — 멈춤")
            if any(r.get("dt_modify") for r in cur): raise SystemExit("사람이 손댄 전표가 있음 — 멈춤")
            if twin or same_day: raise SystemExit(f"중복전표가 될 수 있는 줄 {twin} {same_day} — 멈춤")
        if not APPLY: raise SystemExit("읽기만 — 끝")
        if not resume:
            json.dump({"gen": gen0, "sabk": allr, "cur": cur, "card": list(hit.values()), "todo": T}, open(os.path.join(BK, f"{IDX}_수정전.json"), "w", encoding="utf-8"), ensure_ascii=False)
            json.dump(sorted(want), open(STATE, "w", encoding="utf-8")); print("백업 저장", flush=True)
            for m in months:
                ks = {M.skey(r) for r in cur if int(str(r["da_date"])[4:6]) == m}
                if ks: M.delete_month(sa, m, ks); print(m, "월 삭제", len(ks), flush=True)
        before = json.load(open(os.path.join(BK, f"{IDX}_수정전.json"), encoding="utf-8"))
        gone = {M.skey(r) for r in before["cur"]}; ident = lambda r: (M.skey(r), str(r["ty_mth2"]), won(r["mn_sum"]), clean(r["nm_trade"]))
        newid = lambda r, to: (str(r["da_date"]), to, won(r["mn_sum"]), 0 if to == "58" else won(r["mn_vat"]), clean(r["nm_trade"]))
        vat = collections.defaultdict(list)
        for r in before["cur"]: vat[sig(r["da_date"], r["mn_sum"], r["nm_trade"])].append(r)
        back = collections.Counter(newid(vat[sig(t["da"], t["total"], t["nm"])][0], t["to"]) for t in T if t["to"] != "3")   # 매입매출전표로 다시 가야 할 줄
        def sab_new():   # 남아 있어야 할 줄은 그대로 + 새 줄 = back
            now = [r for v in sabk(sa).values() for r in v]; left = keep.copy(); new = collections.Counter()
            for r in now:
                if left[ident(r)] > 0: left[ident(r)] -= 1
                else: new[newid(r, str(r["ty_mth2"])) if str(r["ty_mth2"]) != "58" else (str(r["da_date"]), "58", won(r["mn_sum"]), won(r["mn_vat"]), clean(r["nm_trade"]))] += 1
            return not +left and new == back
        keep = collections.Counter(ident(r) for r in before["sabk"] if M.skey(r) not in gone)
        def sab_ok(): return collections.Counter(ident(r) for v in sabk(sa).values() for r in v) == keep
        sa.bring_to_front()
        if not (sab_new() if resume and back else sab_ok()) and not sab_ok(): raise SystemExit("삭제 뒤 매입매출전표가 '지울 것만 빠진 상태'가 아님 — 멈춤(백업 있음)")
        now = {r["key"]: r for r in requery(sc) if r["key"] in want}; todo = [k2 for k2, r in now.items() if r["st"] != "2"]
        if len(now) != len(want) or any(now[k2]["st"] != "6" for k2 in todo): raise SystemExit("카드 화면이 '삭제' 상태가 아님 — 멈춤(백업 있음)")
        for key in sorted(todo):
            if want[key]["to"] != "57": cell(sc, key, "ty_mth2", want[key]["to"], "ty_mth2")
            if want[key]["acct"]: cell(sc, key, "nm_acctit_cha", want[key]["acct"], "cd_acctit_cha")
        now = {r["key"]: r for r in rows_of(sc) if r["key"] in want}
        bad = [k2 for k2 in todo if (now[k2]["mth"], now[k2]["chacd"], now[k2]["daecd"], won(now[k2]["total"])) != (want[k2]["to"], want[k2]["acct"] or want[k2]["cha"], want[k2]["dae"], want[k2]["total"])]
        if bad: raise SystemExit(f"유형·계정·금액이 기대와 다름 {bad} — 보내지 않고 멈춤")
        sc.add_locator_handler(info, lambda d: d.locator("button", has_text=re.compile(r"^\s*확인\s*$")).last.click())   # 15번: 조회마다 뜨는 안내 창만 '확인'
        n, dup = M.send_deleted(sc, sorted(todo)) if todo else (0, 0)
        sc.remove_locator_handler(info)
        fin = {r["key"]: r for r in requery(sc) if r["key"] in want}
        print("재전송", n, "중복전표", dup, "상태", dict(collections.Counter((r["st"], r["mth"]) for r in fin.values())), flush=True)
        sa.bring_to_front(); ok1 = sab_new() if back else sab_ok(); gen1 = ledger(sa)
        a, b = collections.Counter(map(gk, before["gen"])), collections.Counter(map(gk, gen1)); new = b - a; exp = collections.Counter()
        for t in T:
            if t["to"] != "3": continue
            exp[(t["da"], "3", t["acct"] or t["cha"], t["total"])] += 1; exp[(t["da"], "4", t["dae"], t["total"])] += 1
        got = collections.Counter()
        for q, c in new.items(): got[(q[0], q[1], q[2], q[4] or q[5])] += c
        json.dump(gen1, open(os.path.join(BK, f"{IDX}_수정후_일반전표.json"), "w", encoding="utf-8"), ensure_ascii=False)
        good = ok1 and got == exp and not (a - b) and not dup and all((r["st"], r["mth"], r["chacd"]) == ("2", want[k2]["to"], want[k2]["acct"] or want[k2]["cha"]) for k2, r in fin.items())
        print("★결과", "모두 맞음" if good else "다름 — 확인 필요", "| 매입매출전표 나머지 그대로", ok1, "| 일반전표 새 줄", sum(new.values()), "기대", sum(exp.values()), "| 매입매출전표 새 줄 기대", sum(back.values()), "| 없어진 줄", sum((a - b).values()), "| 모자람", len(exp - got), "남음", len(got - exp))
        if good: os.replace(STATE, STATE + ".done")
    except (Exception, SystemExit) as e:
        if sc and not sc.is_closed() and "읽기만" not in str(e):
            try:
                sc.screenshot(path=os.path.join(HERE, f"멈춤_{IDX}.png")); print("창 글자:", [x[:300] for x in sc.locator(M.DLG).all_inner_texts()], flush=True)
            except Exception as e2: print("화면 남기기 실패", type(e2).__name__)
        if "읽기만" not in str(e): print("멈춘 까닭:", type(e).__name__, str(e)[:400], flush=True)
        raise
    finally:
        if sc and not sc.is_closed(): sc.close()
        if not sa.is_closed(): sa.close()
