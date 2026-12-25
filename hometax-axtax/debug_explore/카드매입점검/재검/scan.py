# 읽기만: 명단 회사별 신용카드(국세청·카드사)매입 화면 1/1~ 전 줄 → 줄_<명단번호>.json (2026-12-24)
#   python -I scan.py [명단번호 ...]   이미 읽은 회사는 건너뜀
import sys, os, json, time, random, collections, subprocess
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_autoslip_send_axtax as A
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
A.CC_STATES = set(A.CC_STATES) | {"삭제"}
ALL = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; return [...Array(g.getItemCount()).keys()].map(i=>{
  const v=g.getValues(i), o={}; for(const k in v) if(v[k]!=null&&typeof v[k]!=='object'&&!/card|acnt|account/i.test(k)) o[k]=v[k];
  try{o._biz=String((g.getDisplayValues(i)||{}).ty_biz||'')}catch(e){} return o})}"""
BOTH = "--both" in sys.argv   # 국세청·카드사 화면이 같은 줄인지 확인할 때만 둘 다 연다
def others():
    """같은 크롬을 쓰는 다른 자동화 — 있으면 탭을 뺏지 않게 기다린다."""
    o = subprocess.run(["powershell", "-NoProfile", "-Command", "Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | ForEach-Object { \"$($_.ProcessId) $($_.CommandLine)\" }"], capture_output=True, text=True, errors="replace")
    if o.returncode: raise SystemExit("실행 중인 작업을 확인 못 함 — 멈춤")
    return [l for l in o.stdout.splitlines() if ".py" in l and not l.startswith(f"{os.getpid()} ") and "server.py" not in l and "scan.py" not in l and "nps_person" not in l]
def names_of(main, biz):
    """위하고 메인 검색 결과에서 이 사업자번호 줄의 상호들(엉뚱한 회사가 열렸는지 가르는 근거)."""
    d = lambda t: "".join(c for c in str(t) if c.isdigit())
    rows = main.locator("button.btn_quick:visible", has_text="회계").evaluate_all("""es=>es.map(e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''})""")
    got = {A.norm(A.re.split(r"\d{3}-\d{2}-\d{5}", t)[0]) for t in rows if d(biz) in d(t)}
    if not got: raise A.Fail("메인 검색 결과에 이 사업자번호가 없음 — 다른 세션이 검색칸을 바꿨을 수 있음")
    return got
def same_firm(pg, names):
    """탭 제목 '화면이름(18기) - (주)상호' 의 상호가 검색 결과 상호와 같아야 함(2026-12-24, 3번에 6번 자료가 읽힌 일)."""
    for _ in range(10):
        t = pg.title()
        if " - " in t: break
        pg.wait_for_timeout(500)
    got = A.norm(t.split(" - ", 1)[-1]) if " - " in t else ""
    if not got or got not in names: raise A.Fail(f"열린 회사가 다름(제목 '{t[:50]}', 검색 {sorted(names)})")
def wait_quiet():
    """다른 자동화가 30초 내리 없을 때까지."""
    t0 = time.time(); quiet = None
    while quiet is None or time.time() - quiet < 30:
        if others(): quiet = None
        elif quiet is None: quiet = time.time()
        if time.time() - t0 > 14400: raise SystemExit("다른 자동화가 4시간 넘게 도는 중 — 멈춤")
        time.sleep(5)
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(A.CDP).contexts[0]
    main = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1: raise SystemExit(f"위하고 메인 탭 {len(main)}개")
    for idx, kind, name, biz in A.load_targets({int(x) for x in sys.argv[1:] if x.isdigit()}):
        out = os.path.join(HERE, f"줄_{idx}.json")
        if os.path.exists(out): continue
        if others(): wait_quiet()
        sa = None; res = {"idx": idx, "kind": kind, "name": name, "items": {}, "err": []}
        try:
            sa = A.open_smarta(ctx, main[0], biz, name, idx)
            names = names_of(main[0], biz); same_firm(sa, names); cards = A.survey(sa)
            for k, c in enumerate(cards):
                if c[0] not in ("신용카드(국세청)", "신용카드(카드사)") or c[1] != "매입": continue
                if res["items"] and not BOTH: break
                sc = None
                try:
                    with ctx.expect_page(timeout=20000) as np: sa.locator("a.data_svc_card").nth(k).click()
                    sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(4000)
                    if A.is_login(sc): raise SystemExit("로그인 화면 — 중단")
                    same_firm(sc, names); A.cc_prepare(sc, "매입", "0701")
                    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
                    rows = sc.evaluate(ALL)
                    if rows is None: raise A.Fail("그리드 못 잡음")
                    same_firm(sc, names)
                    res["items"][c[0]] = rows
                except A.Fail as e: res["err"].append(f"{c[0]}: {e}")
                except Exception as e: res["err"].append(f"{c[0]}: {str(e).splitlines()[0][:100]}")
                finally:
                    if sc and not sc.is_closed(): sc.close()
        except A.Fail as e: res["err"].append(str(e))
        except Exception as e: res["err"].append(str(e).splitlines()[0][:100])
        finally:
            if sa and not sa.is_closed(): sa.close()
        if not res["err"]: json.dump(res, open(out, "w", encoding="utf-8"), ensure_ascii=False)
        print(idx, kind, {k: (len(v), dict(collections.Counter(f"{r['da_sbook']}"[4:6] + "/" + str(r["ty_jungstat"]) for r in v if str(r["da_sbook"])[4:6] >= "07"))) for k, v in res["items"].items()}, res["err"], flush=True)
        time.sleep(random.uniform(2, 4))
