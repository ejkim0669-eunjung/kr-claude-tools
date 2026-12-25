# -*- coding: utf-8 -*-
"""명령: "장부 점검" / "기장 점검" (2026-12-22, 읽기만 — 위하고 전표는 고치지 않는다, 화면지도 섹션 66)
김은정 담당거래처 명단 회사마다 위하고 SmartA 회계 한 탭에서
  ① 일반전표입력(SABK0102) 1/1~오늘 전체 줄  ② 합계잔액시산표(SACL0104) 응답  ③ 매입매출장(SABK0116) 응답
을 읽어 debug_explore\\장부점검\\자료\\<명단번호>.json 에 두고(--read), 그 자료로
  가. 계정 잔액 점검(음수·성격 반대·가지급금·가수금·미결산·전도금 등 잔액)
  나. 일반전표 이상 금액(그 계정 보통 금액의 10배 넘게 튀는 줄)·같은 적요가 다른 계정에 소수로 들어간 줄
  다. 채권채무 계정 줄 거래처 빈칸(일반전표)
  라. 중복전표(같은 날짜·계정·금액·거래처·적요가 다른 전표번호에 두 번 이상 / 매입매출장 같은 날짜·거래처·금액·유형)
을 찾아 바탕화면 '장부점검_YYYYMMDD.xlsx'(요약 + 회사별 시트, 이상 줄 노란색·사유)로 낸다.
한미식품(한미에프앤에프)은 가·나·다 빼고 라(중복)만. 플레이모도클럽·정자점은 전부 제외.
사용: python -I wehago_book_check_axtax.py --read [--rows 1,5-9] [--redo]   위하고 읽기(회사당 약 1분, 받은 날 자료는 건너뜀)
      python -I wehago_book_check_axtax.py [--rows …]                        엑셀 만들기(브라우저 안 씀) + 저장 뒤 재검사
      python -I wehago_book_check_axtax.py --selftest
판정은 '확인 필요 후보'(짐작)다 — 확인됨은 '잔액 숫자'(시산표 값) 뿐, 사유 칸에 [확인]/[짐작] 으로 구분."""
import sys, os, re, json, time, argparse, datetime, unicodedata, collections, statistics
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm

LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "debug_explore", "장부점검", "자료")
EXCLUDE = ("플레이모도",)
DUP_ONLY = ("한미에프앤에프", "한미식품")   # 중복만 (사용자 지정 2026-12-22)
TODAY = datetime.date.today()


def key(s):
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s or ""))).upper()


def corp(biz):
    return 81 <= int(biz[3:5]) <= 88   # 사업자번호 가운데 두 자리 81~88 = 법인


def load_targets(rows):
    import openpyxl
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if len(biz) != 10 or (rows and i not in rows):
            continue
        out.append((i, str(r[2] or "").strip(), biz))
    return out


def parse_rows(s):
    out = set()
    for p in (s or "").split(","):
        if "-" in p:
            a, b = p.split("-"); out |= set(range(int(a), int(b) + 1))
        elif p.strip():
            out.add(int(p))
    return out


# ---------- 읽기 (브라우저) ----------
import contextlib


class Many(Exception):
    pass


@contextlib.contextmanager
def open_sa(ctx, main, biz, name, pick=None, info=None):
    """cm.open_smarta 와 같고, 같은 사업자번호 회사가 여럿이면 카드 첫 줄이 상호와 맞는 것.
    맞는 카드가 여럿이면 Many(개수) — 짐작으로 고르지 않고 do_read 가 pick=0,1,… 로 모두 읽는다(4·49번, 2026-12-22)."""
    box = main.get_by_placeholder(cm.SEARCH_PH)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    if btn.count() > 1:   # 같은 사업자번호 회사 여럿 — 카드 첫 줄(상호)을 공백·괄호·(주) 떼고 비교
        k = lambda t: re.sub(r"\(주\)|주식회사|[()㈜\s]", "", unicodedata.normalize("NFKC", t))
        cards = [btn.nth(i).evaluate("b => { let e = b; for (let k = 0; k < 6 && e.innerText.length < 40; k++) e = e.parentElement; return e.innerText.split('\\n')[0]; }") for i in range(btn.count())]
        hit = [i for i, c in enumerate(cards) if k(c) == k(name)] or [i for i, c in enumerate(cards) if k(name) in k(c) or k(c) in k(name)]
        if not hit:
            raise cm.Fail(f"'회계' 버튼 {btn.count()}개, 상호 맞는 카드 없음")
        if len(hit) > 1 and pick is None:
            raise Many(len(hit))
        j = hit[pick or 0]
        if info is not None:
            info["card"] = cards[j]
        btn = btn.nth(j)
    elif btn.count() != 1:
        raise cm.Fail(f"'회계' 버튼 {btn.count()}개")
    with ctx.expect_page(timeout=30000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if cm.is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        yield sa
    finally:
        sa.close()


def read_firm(ctx, main, no, name, biz, pick=None):
    from playwright.sync_api import TimeoutError as PWTimeout
    import wehago_research_salary_axtax as W
    info = {}
    with open_sa(ctx, main, biz, name, pick, info) as sa:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click(); sa.wait_for_timeout(500)
        hdr = sa.locator("body").inner_text()[:3000]
        k = lambda t: re.sub(r"\(주\)|주식회사|[()㈜\s]", "", unicodedata.normalize("NFKC", t))
        n, h = k(name), k(hdr)
        if not any(n[i:i + 3] in h for i in range(max(1, len(n) - 2))):   # 머리말 상호는 줄여 보이고 명단 상호와 앞말이 다를 때 있음(68번) — 이어진 3글자(2026-12-22)
            raise cm.Fail("SmartA 탭이 다른 회사")
        # ① 매입매출장 — 메뉴로 들어가야 조회됨(주소만 바꿔 옮기면 5곳에서 조회 응답이 안 옴, 2026-12-22)
        sa.locator("a#menu_3").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SABK0116.text_link").first.click(); sa.wait_for_timeout(6000)
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click(); sa.wait_for_timeout(500)
        try:
            with sa.expect_response(lambda r: "/smarta/sabk0116/tab_search" in r.url, timeout=90000) as ri:   # 큰 곳은 30초 넘음(85번)
                sa.locator("button:visible:has-text('조회')").first.click()
            resp = ri.value
            post = dict(x.split("=", 1) for x in (resp.request.post_data or "").split("&") if "=" in x)
            sales = resp.json()["result"]
        except PWTimeout:
            sales, post = None, {}
        # ② 일반전표입력 (주소로 옮김 — open_slip 과 같은 방법)
        sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SABK0102')}"); sa.wait_for_timeout(6000)
        if "SABK0102" not in sa.url:
            raise cm.Fail("일반전표입력으로 못 옮김")
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click(); sa.wait_for_timeout(500)
        g = re.search(r"(\d{4})\.(\d\d)\.(\d\d)\s*~\s*(\d{4})\.(\d\d)\.(\d\d)", sa.locator("body").inner_text()[:3000])
        if not g:
            raise cm.Fail("머리말 기수 기간을 못 읽음")
        gisu = "".join(g.groups()[:3]), "".join(g.groups()[3:])   # 새 회사는 1기가 설립일부터 — 0101 은 안 먹음(2026-12-22)
        a_md = gisu[0][4:]
        b_md = min(gisu[1], f"{TODAY:%Y%m%d}")[4:]
        for k in range(3):
            try:
                gl = [r for r in W.show_period(sa, a_md, b_md) if r.get("da_date")]; break   # 끝의 빈 입력 줄 빼기
            except W.Stop:
                if k == 2:
                    raise
                sa.wait_for_timeout(2500)
        if gl and not gisu[0] <= str(gl[0].get("da_date", "")) <= gisu[1]:
            raise cm.Fail("일반전표 조회가 이 기수가 아님")
        # ③ 합계잔액시산표 (기간 = 화면 기본: 기수 처음 ~ 오늘 달)
        sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SACL0104')}"); sa.wait_for_timeout(6000)
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click(); sa.wait_for_timeout(500)
        with sa.expect_response(lambda r: "api.wehago.com/smarta/sacl0104/account/" in r.url and r.request.method == "GET", timeout=30000) as ri:
            sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
        tb = ri.value.json(); tb = tb.get("resultData", tb) if isinstance(tb, dict) else tb
        return {"no": no, "biz": biz, "card": info.get("card"), "gisu": gisu, "read": f"{datetime.datetime.now():%Y-%m-%d %H:%M}", "gl": gl, "tb": tb, "sales": sales,
                "sales_from": post.get("from_slip_date"), "sales_to": post.get("to_slip_date")}


def data_files(no):
    """그 번호의 자료 파일들: NNN.json 하나, 또는 같은 번호 회사 여럿이면 NNN-1.json, NNN-2.json …"""
    import glob
    one = os.path.join(DATA, f"{no:03d}.json")
    return [one] if os.path.exists(one) else sorted(glob.glob(os.path.join(DATA, f"{no:03d}-*.json")))


def note(d, sfx=""):
    """요약 비고: 시산표 0줄·2026 기수 아님 등"""
    n = []
    if not (d.get("tb") or {}).get("main_rows"):
        n.append("시산표 0줄 — 장부 자료 없음(새 회사로 짐작)")
    g = d.get("gisu") or ["", ""]
    if g[1] < f"{TODAY.year}0101":
        n.append(f"올해 기수 없음 — {'~'.join(g)} 자료(폐업 등으로 짐작)")
    elif g[0][4:] != "0101":
        n.append(f"기수 {'~'.join(g)}(1월 시작 아님 — 새 회사 또는 다른 결산월)")
    if d.get("sales") is None:
        n.append("매입매출장 못 읽음")
    if d.get("card"):
        n.append("같은 사업자번호 위하고 회사 여럿 — " + ("상호 맞는 카드가 여럿이라 카드별로 따로" if sfx else "상호 맞는 카드로 고름"))
    return " / ".join(n)


def entries(T):
    """명단 → (번호, 꼬리 '' 또는 '-1', 상호, 사업자번호, 자료 파일 또는 None)"""
    for no, name, biz in T:
        fs = data_files(no)
        for f in fs or [None]:
            m = re.search(r"-(\d+)\.json$", f or "")
            yield no, f"-{m.group(1)}" if m else "", name, biz, f


def do_read(targets, redo):
    from playwright.sync_api import sync_playwright
    os.makedirs(DATA, exist_ok=True)
    L = cm.Laps()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        main = cm.wehago_main(ctx)
        if cm.is_login(main):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        for no, name, biz in targets:
            done = data_files(no)
            if not redo and done and all(datetime.date.fromtimestamp(os.path.getmtime(f)) == TODAY for f in done):
                print(f"{no}: 오늘 받은 자료 있음 — 건너뜀", flush=True); continue
            picks = [None]
            while picks:
                pick = picks.pop(0)
                t0 = time.time()
                try:
                    d = read_firm(ctx, main, no, name, biz, pick)
                    f = os.path.join(DATA, f"{no:03d}.json" if pick is None else f"{no:03d}-{pick + 1}.json")
                    json.dump(d, open(f, "w", encoding="utf-8"), ensure_ascii=False, default=str)
                    print(f"{no}{'' if pick is None else f'-{pick + 1}'}: 일반전표 {len(d['gl'])}줄 · 시산표 {len((d['tb'] or {}).get('main_rows') or [])}줄 · 매입매출장 "
                          f"{'못 읽음' if d['sales'] is None else len(d['sales'])}줄 ({time.time()-t0:.0f}초)", flush=True)
                except Many as e:
                    print(f"{no}: 같은 사업자번호에 상호 맞는 회사 {e.args[0]}곳 — 모두 따로 읽음", flush=True)
                    picks = list(range(e.args[0]))
                except SystemExit:
                    raise
                except Exception as e:
                    print(f"{no}: 실패 — {type(e).__name__} {str(e)[:120]}", flush=True)   # SmartA 탭은 open_sa 가 닫음
                cm.rest(2, 4)
        L.lap("읽기")
    print(L)


# ---------- 판단 (브라우저 없음) ----------
from wehago_trade_code_axtax import ACCTS
GENERIC = re.compile(r"전기이월|누락|착오|차액|오류|상계|대체|정리|\?")
PAYROLL = {"801", "802", "803", "804", "805", "806", "503", "504", "505", "506", "507", "508"}
WATCH = re.compile(r"가지급금|가수금|미결산|전도금|현금과부족|미착|가계정|임시")
TAXINV = {11, 12, 13, 51, 52, 53, 54, 55}   # 세금계산서·계산서·수입 유형(ty_mth2)
DECIDED = {(73, "20261129", "sales"): "사용자 결정: 그대로 둠(2026-12-22 카드매출 재전송 확인)"}


def nature(code, name):
    """계정 성격 1=차변 잔액이 정상, -1=대변"""
    c = int(code[:3])
    n = name or ""
    if c <= 250:
        d = 1
    elif c <= 330:
        d = -1
    elif c <= 399:
        d = 1 if re.search(r"자기주식|할인|차손|손실|결손", n) else -1
    elif c <= 450:
        d = 1 if re.search(r"할인|환입|에누리", n) else -1
    elif c <= 900:
        d = 1
    elif c <= 930:
        d = -1
    else:
        d = 1
    if re.search(r"충당금|누계액|현재가치할인|국고보조금|정부보조금", n) and c <= 330:
        d = -d   # 차감 계정
    return d


def sections(tb):
    """시산표 머리 줄로 계정 묶음 → {코드: (손익 여부, 성격 1차변/-1대변)}. 개인 9xx 는 보증금 같은 자산도 있어 코드 범위로는 틀림(2026-12-22)."""
    out, head, pl = {}, "", False
    for r in (tb or {}).get("main_rows") or []:
        g, c = r.get("gubun"), str(r.get("cd_acctit") or "")
        nm = re.sub(r"\s", "", r.get("nm_acctitpr") or r.get("nm_name") or "")
        if g in (0, 1) and not c:
            head, pl = nm, g == 0
        elif g == 3 and re.fullmatch(r"\d{5}", c):
            if pl:
                d = -1 if re.search(r"매출|수익|이익", head) and "원가" not in head else 1
            elif re.search(r"자산|부채|자본|잉여금|포괄", head):
                d = 1 if "자산" in head else -1
                if re.search(r"충당금|누계액|현재가치할인|국고보조금|정부보조금", nm):
                    d = -d   # 차감 계정
            else:
                d = nature(c, nm)   # 머리 줄 없음 — 코드 범위(차감 계정 포함)
            if re.search(r"할인|매출환입|에누리|자기주식|결손|차손|인출금|중간배당|발행비", nm) and d < 0 and not re.search(r"충당금|누계액", nm):
                d = 1   # 차변이 정상인 차감 계정(개인 인출금·중간배당금·신주발행비, 2026-12-22)
            out[c] = (pl, d)
    return out


def amt(r):
    return int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)


def check_tb(tb):
    """→ [(코드, 계정, 차변잔액, 대변잔액, 사유)] 시산표 계정 줄 전부(사유 빈칸 = 이상 없음)"""
    out = []
    sec = sections(tb)
    for r in tb.get("main_rows") or []:
        if r.get("gubun") != 3 or not re.fullmatch(r"\d{5}", str(r.get("cd_acctit") or "")):
            continue
        code, name = r["cd_acctit"], r.get("nm_acctitpr") or re.sub(r"\s", "", r.get("nm_name") or "")
        dr, cr = float(r.get("llp") or 0), float(r.get("rrp") or 0)
        bal = dr - cr
        why = []
        if bal and (bal > 0) != (sec.get(code, (0, nature(code, name)))[1] > 0):   # 시산표는 묶음 쪽 칸에 음수로 반대 잔액을 보임 — 칸 부호 말고 차변−대변 방향으로
            why.append(f"[확인] 잔액이 계정 성격과 반대({'차변' if bal > 0 else '대변'} 잔액) — 전표 방향·계정 확인")
        if bal and WATCH.search(name):
            why.append("[확인] 결산 전 정리할 잔액(가지급·가수·미결산 성격)")
        out.append((code, name, dr, cr, " / ".join(why)))
    return out


def check_gl(gl, dup_only=False, exp_codes=None):
    """→ [(종류, 줄, 사유)] 종류 = 튀는금액/계정다름/거래처빈칸/거래처다름/중복"""
    hits = []
    if not dup_only:
        exp = collections.defaultdict(list)
        for r in gl:
            c = str(r.get("cd_acctit") or "")
            if (c in exp_codes) if exp_codes is not None else (c[:1] in "5678" or "931" <= c[:3] <= "960"):
                exp[c].append(r)
        for c, L in exp.items():   # 튀는 금액
            a = [amt(r) for r in L if amt(r)]
            if len(a) < 8:
                continue
            med = statistics.median(abs(x) for x in a)
            for r in L:
                if med and abs(amt(r)) >= max(20 * med, 2_000_000):   # 처음 10배·100만은 16번 140줄로 너무 많았음
                    hits.append(("튀는금액", r, f"[짐작] 이 계정 일반전표 보통 금액(중앙값)의 {abs(amt(r)) / med:.0f}배(20배·200만 이상만)"))
        by = collections.defaultdict(collections.Counter)   # 같은 적요 → 계정
        for c, L in exp.items():
            for r in L:
                k = key(r.get("nm_remark"))
                if len(k) >= 2 and not GENERIC.search(k) and not k.isdigit():
                    by[k][c] += 1
        for c, L in exp.items():
            for r in L:
                cnt = by.get(key(r.get("nm_remark")))
                if not cnt or sum(cnt.values()) < 5:
                    continue
                top, n = cnt.most_common(1)[0]
                if top != c and n >= 0.8 * sum(cnt.values()) and not (top[:3] in PAYROLL and c[:3] in PAYROLL):
                    nm = next((x.get("nm_acctit") for x in exp[top]), top)
                    hits.append(("계정다름", r, f"[짐작] 같은 적요 {sum(cnt.values())}줄 중 {n}줄은 {nm}({top})"))
        tr_acct = lambda r: str(r.get("cd_acctit") or "")[:3] in ACCTS or re.search(r"보증금|차입금|대여금", r.get("nm_acctit") or "")
        T = [r for r in gl if tr_acct(r)]
        seen = collections.defaultdict(collections.Counter)
        for r in T:
            k = key(r.get("nm_remark"))
            if (r.get("cd_trade") or "").strip() and len(k) >= 2 and not GENERIC.search(k):
                seen[(r["cd_acctit"], k)][(r.get("cd_trade") or "").strip()] += 1
        for r in T:
            t = (r.get("cd_trade") or "").strip()
            if not t:
                hits.append(("거래처빈칸", r, "[확인] 채권채무 계정 줄에 거래처코드 없음"))
                continue
            cnt = seen.get((r["cd_acctit"], key(r.get("nm_remark"))))
            if cnt and sum(cnt.values()) >= 4:
                top, n = cnt.most_common(1)[0]
                if top != t and n >= 0.9 * sum(cnt.values()) and cnt[t] <= 2:
                    hits.append(("거래처다름", r, f"[짐작] 같은 계정·적요 {sum(cnt.values())}줄 중 {n}줄은 거래처코드 {top}"))
    slips = collections.defaultdict(list)   # 중복전표: 같은 날 전표 내용(계정·금액·거래처·적요)이 통째로 같은 다른 번호
    for r in gl:
        slips[(str(r["da_date"]), str(r["no_acct"]))].append(r)
    sig = collections.defaultdict(list)
    for (d, no), L in slips.items():
        sig[(d, tuple(sorted((str(r.get("cd_acctit")), int(r.get("mn_bungae1") or 0), int(r.get("mn_bungae2") or 0),
                               (r.get("cd_trade") or "").strip(), key(r.get("nm_remark"))) for r in L)))].append(no)
    for (d, no), L in slips.items():   # 차대 불일치: 대체 줄(3·4·5·6) 차변합 ≠ 대변합 (출금·입금 줄은 현금 짝이 숨어 있음) — 24번 시산표 차대 차이와 같은 값(2026-12-22)
        T_ = [r for r in L if str(r.get("ty_gubn")) in ("3", "4", "5", "6")]
        gap = sum(int(r.get("mn_bungae1") or 0) for r in T_) - sum(int(r.get("mn_bungae2") or 0) for r in T_)
        if gap:
            for r in L:
                hits.append(("차대불일치", r, f"[확인] 이 전표 차변합≠대변합({len(str(abs(gap)))}자리 차이) — 시산표 합계도 안 맞음"))

    def apart(nos):   # 입력 시각이 5분 넘게 다른 전표가 있어야 — 한 번에 같이 들어간 같은 내용(카드 일괄 등)은 정상 반복으로 봄(2026-12-22, 16번 173묶음 모두 같은 때)
        ts = []
        for no in nos:
            t = str(slips[(d, no)][0].get("dt_insert") or "")[:16]
            try:
                ts.append(datetime.datetime.fromisoformat(t))
            except ValueError:
                return True   # 시각을 못 읽으면 후보로 남김
        return max(ts) - min(ts) > datetime.timedelta(minutes=5)
    for (d, _), nos in sig.items():
        if len(nos) > 1 and apart(nos):
            for no in nos:
                for r in slips[(d, no)]:
                    hits.append(("중복", r, f"[짐작] 같은 날 내용이 똑같은 전표 {len(nos)}장(번호 {','.join(nos)})"))
    return hits


def check_sales(sales, no):
    """매입매출장 중복 후보: 같은 날짜·매출/매입·유형·거래처·공급가·세액·품명, 다른 전표번호"""
    g = collections.defaultdict(list)
    for s in sales or []:
        if s.get("ty_col") is not None:
            continue   # 소계·합계 줄
        if s.get("ty_mth2") not in TAXINV and int(s.get("mn_sum") or 0) < 300_000:
            continue   # 카드·현금영수증은 같은 날 같은 금액이 흔함 — 30만 이상만(2026-12-22)
        g[(str(s.get("da_date")), s.get("ty_mth"), s.get("ty_mth2"), str(s.get("cd_trade") or "").strip(),
           int(s.get("mn_sum") or 0), int(s.get("mn_vat") or 0), key(s.get("nm_good")))].append(s)
    out = []
    rep = collections.Counter(k[1:] for k, L in g.items() if len({str(s.get("no_acct")) for s in L}) > 1)
    for k, L in g.items():
        nos = sorted({str(s.get("no_acct")) for s in L})
        if len(nos) > 1 and rep[k[1:]] < 3:   # 같은 묶음이 3번 넘게(달마다) 되풀이되면 정상 반복(59번 리스 계산서 4장씩, 2026-12-22)
            note = DECIDED.get((no, k[0], "sales"))
            for s in L:
                out.append(("중복(매입매출)", s, note or f"[짐작] 같은 날짜·거래처·금액·품명 매입매출전표 {len(nos)}장"))
    return out


def selftest():
    G = lambda d, no, c, b1, b2, t="", rm="": {"da_date": d, "no_acct": no, "cd_acctit": c, "nm_acctit": c, "mn_bungae1": b1, "mn_bungae2": b2, "cd_trade": t, "nm_remark": rm,
                                              "dt_insert": f"2026-01-0{min(no, 9)}T10:00:00"}
    gl = [G(20260105, 1, "81100", 100, 0, rm="커피"), G(20260105, 1, "10300", 0, 100),
          G(20260105, 2, "81100", 100, 0, rm="커피"), G(20260105, 2, "10300", 0, 100),       # 1·2 중복
          G(20260106, 3, "25300", 0, 50, "  "), G(20260106, 3, "81100", 50, 0, rm="커피")]   # 미지급금 거래처 빈칸
    gl += [G(20260110 + i, 10 + i, "81300", 10000, 0, rm=f"식대{i}") for i in range(8)] + [G(20260120, 30, "81300", 5_000_000, 0, rm="큰건")]
    gl += [G(20260201 + i, 40 + i, "81100", 10, 0, rm="커피") for i in range(4)] + [G(20260202, 50, "81300", 10, 0, rm="커피")]
    h = check_gl(gl)
    kinds = collections.Counter(k for k, _, _ in h)
    assert kinds["중복"] == 4 and kinds["거래처빈칸"] == 1 and kinds["튀는금액"] == 1 and kinds["계정다름"] == 1, kinds
    ub = [G(20260301, 60, "81100", 100, 0), G(20260301, 60, "10300", 0, 90)]
    ub[0]["ty_gubn"] = "3"; ub[1]["ty_gubn"] = "4"
    assert [k for k, _, _ in check_gl(ub, True)] == ["차대불일치"] * 2
    assert check_gl(gl, dup_only=True) and all(k == "중복" for k, _, _ in check_gl(gl, True))
    tb = {"main_rows": [{"gubun": 3, "cd_acctit": "25400", "nm_acctitpr": "예수금", "llp": 0, "rrp": -5},
                        {"gubun": 3, "cd_acctit": "13400", "nm_acctitpr": "가지급금", "llp": 7, "rrp": 0},
                        {"gubun": 3, "cd_acctit": "20300", "nm_acctitpr": "감가상각누계액", "llp": 0, "rrp": 9},
                        {"gubun": 3, "cd_acctit": "81100", "nm_acctitpr": "복리후생비", "llp": 3, "rrp": 0}]}
    w = [x[4] for x in check_tb(tb)]
    t2 = {"main_rows": [{"gubun": 1, "cd_acctit": "", "nm_name": "비유동자산"}, {"gubun": 3, "cd_acctit": "96200", "nm_acctitpr": "임차보증금", "llp": 5, "rrp": 0},
                        {"gubun": 0, "cd_acctit": "", "nm_name": "영업외수익"}, {"gubun": 3, "cd_acctit": "90100", "nm_acctitpr": "이자수익", "llp": 0, "rrp": 3},
                        {"gubun": 0, "cd_acctit": "", "nm_name": "매출원가"}, {"gubun": 3, "cd_acctit": "45100", "nm_acctitpr": "상품매출원가", "llp": 4, "rrp": 0}]}
    t2["main_rows"] += [{"gubun": 1, "cd_acctit": "", "nm_name": "자본금"}, {"gubun": 3, "cd_acctit": "33800", "nm_acctitpr": "인출금", "llp": 9, "rrp": 0},
                        {"gubun": 1, "cd_acctit": "", "nm_name": "기타포괄손익누계액"}, {"gubun": 3, "cd_acctit": "98100", "nm_acctitpr": "매도가능증권평가익", "llp": 0, "rrp": 2}]
    assert not any(x[4] for x in check_tb(t2)), check_tb(t2)
    assert "반대" in w[0] and "정리할" in w[1] and not w[2] and not w[3], w
    same = [dict(r, dt_insert="2026-03-01T09:00") for r in gl[:4]]   # 같은 때 함께 들어간 같은 내용 → 중복 아님
    assert not [k for k, _, _ in check_gl(same, True)]
    S = lambda no: {"ty_col": None, "da_date": "20261129", "ty_mth": 1, "ty_mth2": 11, "cd_trade": "1", "mn_sum": 5, "mn_vat": 0, "nm_good": "x", "no_acct": no}
    many = [dict(S(n), da_date=f"2026{m:02d}01") for m in range(1, 5) for n in (1, 2)]
    assert check_sales(many, 5) == []
    assert len(check_sales([S(1), S(2)], 5)) == 2 and "사용자 결정" in check_sales([S(1), S(2)], 73)[0][2]
    assert corp("1238112345") and not corp("1234512345")
    R, Q = prep_rows(tb, [], True, "")
    st = {r[0]: r[4] for r in R}
    assert st["가지급금·가수금"] == "확인 필요" and st["재고자산"] == "해당 없음" and any("가지급금" in q[1] for q in Q), st
    sale = lambda v: {r[0]: r[4] for r in prep_rows({"main_rows": [{"gubun": 3, "cd_acctit": "40100", "nm_acctitpr": "상품매출", "llp": 0, "rrp": v * TODAY.month / 12}]}, [], False, "")[0]}["생계형 창업 세액감면"]
    assert sale(104_000_000) == "확인 필요" and sale(200_000_000) == "해당 없음"
    old = prep_rows({"main_rows": [{"gubun": 3, "cd_acctit": "40100", "nm_acctitpr": "상품매출", "llp": 0, "rrp": 100}]}, [], False, "", [f"{Y - 1}0101", f"{Y - 1}1231"])[0]
    assert {r[0]: r[3] for r in old}["생계형 창업 세액감면"] == 100   # 지난해 기수는 환산 안 함
    assert biz_type("도소매")[1] == 1_500_000_000 and biz_type("서비스")[0] == 75_000_000
    print("selftest 통과")


# ---------- 엑셀 ----------
def build(T):
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment
    Y = PatternFill("solid", fgColor="FFFF00")
    B = Font(bold=True)
    wb = openpyxl.Workbook()
    sm = wb.active; sm.title = "요약"
    head = ["번호", "상호", "구분", "기수", "읽은 시각", "일반전표 줄", "매입매출장 줄", "반대잔액", "정리할잔액", "튀는금액", "계정다름",
            "거래처빈칸", "거래처다름", "중복(일반)", "중복(매입매출)", "차대불일치", "비고"]
    sm.append(["김은정 거래처 장부 점검 — 읽기만, 위하고 전표 안 고침. [확인]=위하고 값 그대로 / [짐작]=확인 필요 후보. 노란색=이상 후보"])
    sm.append(["중복 기준: 일반전표 = 같은 날 전표 내용 통째 같고 입력 시각 5분 넘게 다름(한꺼번에 들어간 같은 내용은 정상 반복으로 봄) / 매입매출 = 세금계산서·계산서 유형 + 카드·현금 30만 이상. "
               "튀는금액 = 비용 계정 중앙값 20배·200만 이상. 매입매출전표↔일반전표 이중 입력은 이 점검에 없음"])
    sm.append(head)
    for c in sm[3]:
        c.font = B
    expect = {}
    for no, sfx, name, biz, f in entries(T):
        if not f:
            sm.append([no, name, "법인" if corp(biz) else "개인"] + [""] * 13 + ["자료 없음(위하고에서 못 읽음)"]); continue
        d = json.load(open(f, encoding="utf-8"))
        name = d.get("card") or name
        dup_only = any(x in name for x in DUP_ONLY)
        tbr = [] if dup_only else check_tb(d["tb"] or {})
        exp = {c for c, (pl, nat) in sections(d["tb"]).items() if pl and nat > 0}   # 손익 묶음의 차변 계정 = 비용
        hits = check_gl(d["gl"], dup_only, exp) + check_sales(d["sales"], no)
        kc = collections.Counter(k for k, _, _ in hits)
        nk = lambda k: len({id(r) for kk, r, _ in hits if kk == k})
        flagged = {id(r) for _, r, _ in hits}
        sm.append([f"{no}{sfx}", name, "법인" if corp(biz) else "개인", "~".join(d.get("gisu") or []), d["read"], len(d["gl"]),
                   "못 읽음" if d["sales"] is None else len(d["sales"]),
                   sum("반대" in x[4] for x in tbr), sum("정리할" in x[4] for x in tbr), nk("튀는금액"), nk("계정다름"),
                   nk("거래처빈칸"), nk("거래처다름"), nk("중복"), nk("중복(매입매출)"), nk("차대불일치"),
                   " / ".join(x for x in ("한미 규칙: 중복만" if dup_only else "", note(d, sfx)) if x)])
        ws = wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "", f"{no:03d}{sfx} {name}")[:31])
        ws.append([f"{no}{sfx}. {name} ({'법인' if corp(biz) else '개인'}) 기수 {'~'.join(d.get('gisu') or [])} · 읽은 시각 {d['read']}"])
        ws.append([])
        ws.append(["1. 합계잔액시산표 계정 잔액" + (" — 한미 규칙으로 점검 안 함" if dup_only else "")]); ws.cell(ws.max_row, 1).font = B
        ws.append(["코드", "계정", "차변잔액", "대변잔액", "사유"])
        for c in ws[ws.max_row]:
            c.font = B
        ny = 0
        for row in tbr:
            ws.append(list(row))
            if row[4]:
                ny += 1
                for c in ws[ws.max_row]:
                    c.fill = Y
        ws.append([])
        ws.append(["2. 확인 필요 줄 (일반전표·매입매출장)"]); ws.cell(ws.max_row, 1).font = B
        ws.append(["종류", "날짜", "전표번호", "계정코드", "계정", "거래처코드", "거래처", "적요/품명", "차변·공급가", "대변·세액", "사유"])
        for c in ws[ws.max_row]:
            c.font = B
        merged = collections.OrderedDict()   # 한 줄에 사유 여럿이면 한 줄로
        for k, r, why in hits:
            m = merged.setdefault(id(r), [k, r, []]); m[2].append(why)
            if k not in m[0]:
                m[0] += "," + k
        for k, r, whys in merged.values():
            if k.startswith("중복(매입매출)"):
                vals = [k, r.get("da_date"), r.get("no_acct"), r.get("cd_acctit"), r.get("nm_acctit"), str(r.get("cd_trade") or "").strip(),
                        r.get("nm_trade"), r.get("nm_good"), r.get("mn_sum"), r.get("mn_vat")]
            else:
                vals = [k, r.get("da_date"), r.get("no_acct"), r.get("cd_acctit"), r.get("nm_acctit"), (r.get("cd_trade") or "").strip(),
                        r.get("nm_trade"), r.get("nm_remark"), r.get("mn_bungae1"), r.get("mn_bungae2")]
            ws.append(vals + [" / ".join(whys)])
            decided = all("사용자 결정" in w for w in whys)
            if not decided:
                ny += 1
                for c in ws[ws.max_row]:
                    c.fill = Y
        for col, w in zip("ABCDEFGHIJK", (12, 22, 10, 10, 14, 12, 20, 30, 14, 14, 60)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=4):
            for c in row:
                if isinstance(c.value, (int, float)) and c.column in (3, 4, 9, 10):
                    c.number_format = "#,##0"
        expect[ws.title] = ny
    for col, w in zip("ABCDEFGHIJKLMNOPQ", (6, 24, 6, 20, 17) + (9,) * 11 + (30,)):
        sm.column_dimensions[col].width = w
    sm.freeze_panes = "C4"
    dst = os.path.join(cm.DESKTOP, f"장부점검_{TODAY:%Y%m%d}.xlsx")
    try:
        wb.save(dst)
    except PermissionError:
        dst = dst[:-5] + f"_{datetime.datetime.now():%H%M}.xlsx"; wb.save(dst)
    # 재검사: 다시 열어 시트마다 노란 줄 수 = 계산한 수, 시산표 차변합=대변합(읽기가 맞는지)
    wb2 = openpyxl.load_workbook(dst)
    bad = []
    for t, n in expect.items():
        got = sum(1 for row in wb2[t].iter_rows(min_row=5) if row[0].fill.fgColor.rgb in ("FFFFFF00", "00FFFF00"))
        if got != n:
            bad.append(f"{t[:3]} 노란 줄 {got}≠{n}")
    for no, sfx, name, biz, f in entries(T):
        if f:
            ms = (json.load(open(f, encoding="utf-8"))["tb"] or {}).get("main_sum")
            if isinstance(ms, dict) and ms and abs(float(ms.get("l_prc") or 0) - float(ms.get("r_prc") or 0)) > 1:
                gl = json.load(open(f, encoding="utf-8"))["gl"]
                gap = sum(int(r.get("mn_bungae1") or 0) - int(r.get("mn_bungae2") or 0) for r in gl if str(r.get("ty_gubn")) in ("3", "4", "5", "6"))
                if round(float(ms["l_prc"]) - float(ms["r_prc"])) != gap:   # 같으면 장부의 차대 불일치(차대불일치 줄로 보고), 다르면 읽기 문제
                    bad.append(f"{no}{sfx} 시산표 차대 차이 ≠ 일반전표 차대 차이")
    print(f"저장: {dst}")
    print(f"재검사: 시트 {len(expect)}개, " + ("문제 없음" if not bad else "문제 " + "; ".join(bad)))


# ---------- 결산 준비: 세무조정 사항·회사 요청자료 (시산표·일반전표 자료로, 브라우저 안 씀) ----------
PREV = os.path.join(cm.DESKTOP, "2026년 귀속 결산")   # settlement_prep 결과(설정\<상호>.json 회사) 있으면 그대로 붙임
FINE = re.compile("경찰청|과태료|가산세|범칙|벌금|체납")
Y = TODAY.year


def biz_type(up):
    """업태 글자 → (복식부기 기준, 성실신고 기준) 원. 짐작(업태 글자 판정, 소득세법 시행령 208조 5항 업종 구분)"""
    up = up or ""
    if re.search(r"도매|소매|농업|임업|어업|광업|부동산매매", up):
        return 300_000_000, 1_500_000_000
    if re.search(r"제조|음식|숙박|건설|전기|가스|수도|운수|창고|정보통신|금융|보험|상품중개|하수|폐기물", up):
        return 150_000_000, 750_000_000
    return 75_000_000, 500_000_000


def prep_rows(tb, gl, is_corp, up, gisu=None):
    """→ (세무조정 줄 [(항목, 근거, 장부 현황, 금액, 상태, 할 일)], 요청 줄 [(구분, 내용)]) — 시산표 잔액 있을 때만 '자료 요청/확인 필요'"""
    T = {}
    for r in (tb or {}).get("main_rows") or []:
        c = str(r.get("cd_acctit") or "")
        if r.get("gubun") == 3 and re.fullmatch(r"\d{5}", c):
            T[c] = (r.get("nm_acctitpr") or "", round(float(r.get("llp") or 0) - float(r.get("rrp") or 0)))
    bal = lambda *ps: sum(v for c, (n, v) in T.items() if c[:3] in ps)
    named = lambda rx: sum(v for c, (n, v) in T.items() if re.search(rx, n))
    has = lambda *ps: any(v for c, (n, v) in T.items() if c[:3] in ps)
    hasn = lambda rx: any(v for c, (n, v) in T.items() if re.search(rx, n))
    sales = -sum(v for c, (n, v) in T.items() if "401" <= c[:3] <= "430" and not re.search(r"할인|환입|에누리", n))
    months = 12 if gisu and gisu[0][:4] < str(Y) else TODAY.month   # 연 환산 = 오늘 달까지 누계 × 12/달수, 지난해 기수(1~3월 결산)면 그대로
    year_sales = sales * 12 / months
    ent = bal("813", "513")
    gm = 12
    if gisu and gisu[0][:4] == gisu[1][:4]:
        gm = int(gisu[1][4:6]) - int(gisu[0][4:6]) + 1   # 1기 새 회사 = 사업연도 월수(월할, 법인세 교재 171쪽)
    ent_lim = 36_000_000 * gm / 12 + min(sales, 10_000_000_000) * 0.003 + max(sales - 10_000_000_000, 0) * 0.002
    G = lambda *ps: [r for r in gl if str(r.get("cd_acctit"))[:3] in ps]
    gj_over = [r for r in G("813", "513") if re.search("경조|조의|부의|축의|화환", r.get("nm_remark") or "") and amt(r) > 200_000]
    fine = [r for r in G("817", "517", "960") if FINE.search((r.get("nm_remark") or "") + (r.get("nm_trade") or ""))]
    NA, REQ_, CHK, OK = "해당 없음", "자료 요청", "확인 필요", "준비됨"
    car = has("208") or has("822", "522")
    R = [
        ("결산 감가상각", "법인세법 23조 / 소득세법 33조(결산조정)", "유형·무형자산 잔액", named(r"건물|구축물|기계|차량|비품|공구|시설|소프트웨어|개발비") or None,
         REQ_ if hasn(r"건물|구축물|기계|차량|비품|공구|시설|소프트웨어|개발비") else NA, "올해 취득·처분 자산 내역 받아 대장 반영 → 12월 결산자료입력에 연 상각비"),
        ("업무용승용차", "법인세법 27조의2 / 소득세법 33조의2", "208 차량운반구·822/522 차량유지비", bal("822", "522") or None, REQ_ if car else NA,
         "승용차만: 업무전용자동차보험·운행기록부(관련비용 1,500만 넘으면), 감가상각 연 800만 한도(법인세 교재 296~297쪽)" + ("" if is_corp else "(복식부기의무자, 성실신고확인대상은 전용보험 필수)")),
        ("기업업무추진비", "법인세법 25조 / 소득세법 35조", f"813·513 누계, 한도 짐작 3,600만×{gm}/12+수입금액×0.3%(중소 가정, 법인세 교재 171·176쪽)", ent or None,
         NA if not ent else CHK if ent > ent_lim * 0.8 or gj_over else OK, f"경조사비 20만 초과 {len(gj_over)}줄(일반전표만 봄), 3만 초과 적격증빙"),
        ("세금과공과·과태료", "법인세법 21조 / 소득세법 33조", f"817·517·960 일반전표 적요에 과태료·가산세 낱말 {len(fine)}줄(짐작)", round(sum(amt(r) for r in fine)) or None,
         CHK if fine else OK, "과태료·가산세·벌금은 필요경비/손금 불산입"),
        ("재고자산", "법인세법 42조 / 소득세법 39조", "상품·제품·원재료·재공품 잔액", bal("146", "150", "153", "162", "168", "169") or None,
         REQ_ if has("146", "150", "153", "162", "168", "169", "451", "455") else NA, "12/31 기준 재고현황(품목·수량·단가)"),
        ("대손충당금", "법인세법 34조 / 소득세법 28조", "108 외상매출금·109 대손충당금", bal("108") or None, CHK if bal("108") > 0 else NA,
         "기말 채권 잔액 확정 뒤 1% 보충, 회수 못 할 채권 증빙"),
        ("선급비용(보험료)", "법인세법 40조", "133 선급비용·821/521 보험료", bal("821", "521") or None, REQ_ if has("133", "821", "521") else NA, "보험증권으로 미경과분 계산"),
        ("차입금·이자비용", "법인세법 28조 / 소득세법 33조", "260·293 차입금 / 931 이자비용", bal("931") or None, REQ_ if has("260", "293", "931") else NA,
         "대출현황·이자상환내역, 12월 미지급이자(262)" + ("" if is_corp else ", 초과인출금 지급이자 불산입 점검(부채>사업용자산)")),
        ("이자수익 원천징수", "법인세법 73조", "901 이자수익", -bal("901") or None, REQ_ if has("901") else NA,
         "이자소득 원천징수 내역 → 선납세금" if is_corp else "사업소득 아님(이자소득) — 수입금액에서 빼고 원천징수 확인"),
        ("퇴직급여", "법인세법 33조 / 소득세법 29조", "806·508 퇴직급여 / 295 충당부채", bal("806", "508") or None,
         OK if has("295") else CHK if has("806", "508") else NA, "퇴직연금(DC/DB) 가입 여부·연말 추계액"),
        ("통합고용세액공제", "조특법 29조의8", "801·802·503·504 급여 계정", None, REQ_ if has("801", "802", "503", "504") else NA, "입·퇴사 명단, 지난해 대비 상시근로자 증감"),
        ("부가세 예수·대급 정리", "부가세법", "255 부가세예수금·135 부가세대급금", None, CHK if has("255", "135") else NA, "2기 확정신고 뒤 12/31 미지급세금·미수금으로 정리"),
        ("가지급금·가수금", "법인세법 52조·28조", "134 가지급금 / 257 가수금", bal("134") or None,
         CHK if has("134", "257") else NA, "가지급금 인정이자·지급이자 불산입, 가수금은 대표 차입 정리"),
        ("기부금", "법인세법 24조 / 소득세법 34조", "933 기부금", bal("933") or None, REQ_ if has("933") else NA, "기부금 영수증, 종류별 한도"),
        ("임대료·간주임대료", "부가세법 29조", "이름에 임대료·임대보증금 든 계정", -named(r"임대료") or None, CHK if hasn(r"임대료|임대보증금") else NA, "보증금 간주임대료 부가세, 임대차계약서"),
        # 연 환산이 짐작이라 기준의 1.2배까지 넓게 표시. 창업일·업종·지역은 자료에 없어 사람이 확인
        ("생계형 창업 세액감면", "조특법 6조 6항", f"수입금액 연환산(짐작) ↔ 1억400만원 / 업태 '{up}'", round(year_sales) or None,
         CHK if year_sales <= 104_000_000 * 1.2 else NA, "창업 5년 이내·감면업종(6조 3항)인지, 1년 미만은 1년으로 환산. 감면율: 2025년까지 창업 = 과밀억제권역 밖 100%·안 50% / "
         "2026년 창업 = 수도권 밖·인구감소지역 100%·그 밖의 수도권 75%·과밀 50%. 승계·법인전환·재개업은 제외, 세액감면신청서"),
    ]
    if is_corp:
        R += [("법인세등·선납세금", "법인세법 21조", "998 법인세등 / 136 선납세금", bal("998") or None, OK, "연말 법인세 추산 계상, 중간예납·원천징수 대조"),
              ("세액감면·최저한세", "조특법 7조 등", "-", None, CHK, "지난해 감면 종류 그대로인지(업종·소재지), 중소기업기준검토표"),
              ("주식등변동상황명세서", "법인세법 119조", "-", None, CHK, "올해 주식 변동 있는지")]
    else:
        bk, sung = biz_type(up)
        R += [("성실신고확인 대상", "소득세법 70조의2", f"수입금액 연환산(짐작) / 업태 '{up}' 기준", round(year_sales) or None,
               CHK if year_sales >= sung * 0.8 else OK, f"기준 {sung // 100_000_000 if sung >= 100_000_000 else sung / 100_000_000}억 — 넘으면 성실신고확인서·6월 신고"),
              ("장부 의무(복식/간편)", "소득세법 160조", "2027년 의무 판정용(올해 수입금액)", round(year_sales) or None, OK, f"복식부기 기준 {bk / 100_000_000:g}억"),
              ("대표자 인건비·보험료", "소득세법 33조", "급여에 대표 본인 있으면 불산입 / 대표 건강보험료는 필요경비", None, CHK, "대표 본인 4대보험 납부내역(건강=필요경비, 연금=소득공제)"),
              ("가사 관련 경비", "소득세법 33조", "차량·통신·카드 개인 사용", None, CHK, "개인 사용분은 인출금 처리"),
              ("인적공제·소득공제", "소득세법 50~52조", "-", None, REQ_, "부양가족, 노란우산·연금저축 납입증명, 기부금 영수증(성실신고자는 의료·교육비)")]
    REQTXT = {"결산 감가상각": f"{Y}년 새로 산 자산·처분한 자산 내역(계약서·세금계산서)", "업무용승용차": f"차량 운행기록부·업무전용자동차보험 증권({Y}년)",
              "재고자산": f"{Y}년 12월 31일 기준 재고현황(품목·수량·단가)", "선급비용(보험료)": "보험증권(보험기간이 보이는 것)",
              "차입금·이자비용": f"대출현황·이자상환내역({Y}년, 은행 발급)", "이자수익 원천징수": f"이자소득 원천징수 내역({Y}년, 은행 발급)",
              "통합고용세액공제": f"{Y}년 직원 입사·퇴사 명단", "기부금": "기부금 영수증", "인적공제·소득공제": "부양가족 명단·노란우산공제·연금저축 납입증명"}
    Q = [("자료", REQTXT[r[0]]) for r in R if r[4] == REQ_ and r[0] in REQTXT]
    if fine:
        Q.append(("확인", f"과태료·가산세로 보이는 납부 {len(fine)}건 — 무엇인지"))
    if has("134"):
        Q.append(("확인", "대표·임직원 대여금(가지급금) 내역과 약정서"))
    if has("257"):
        Q.append(("확인", "대표가 회사에 넣은 돈(가수금) 내역"))
    if has("806", "508") and not has("295"):
        Q.append(("확인", "퇴직연금 가입 여부(DC/DB)"))
    if gj_over:
        Q.append(("확인", f"거래처 경조사비 {len(gj_over)}건 — 청첩장·부고 등 증빙"))
    if hasn(r"임대료|임대보증금"):
        Q.append(("자료", "임대차계약서(새로 맺거나 바뀐 것)"))
    Q.append(("확인", f"{Y}년 주식(지분) 변동이 있었는지" if is_corp else "통장·카드 중 개인 사용분이 있는지"))
    return R, Q


def prev_prep(name):
    """설정\\<상호>.json 회사면 바탕화면 '2026년 귀속 결산' 아래 최신 <상호>_세무조정_준비상황_*.xlsx"""
    import glob
    for f in glob.glob(os.path.join(HERE, "debug_explore", "결산준비", "설정", "*.json")):
        n = os.path.basename(f)[:-5]
        if key(n) in key(name) or key(name) in key(n):   # 앞 4글자만 보면 '아이러브안과' 설정이 다른 아이러브 회사에 걸림
            hit = sorted(glob.glob(os.path.join(PREV, "**", f"{n}_세무조정_준비상황_*.xlsx"), recursive=True), key=os.path.getmtime)
            return hit[-1] if hit else None
    return None


def build_prep(T):
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment
    up = {}
    for i, r in enumerate(openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True), 1):
        up[i] = str(r[7] or "")
    COLOR = {"준비됨": "E2EFDA", "자료 요청": "FCE4D6", "확인 필요": "FFF2CC"}
    B = Font(bold=True)
    wb = openpyxl.Workbook(); sm = wb.active; sm.title = "요약"
    sm.append([f"김은정 거래처 {Y} 결산 준비 — 세무조정 사항·회사 요청자료 (시산표 {TODAY} 읽은 누계 기준, 한도·판정 금액은 짐작)"])
    sm.append(["번호", "상호", "구분", "자료 요청", "확인 필요", "요청 줄", "비고"])
    for c in sm[2]:
        c.font = B
    expect = {}
    for no, sfx, name, biz, f in entries(T):
        is_corp = corp(biz)
        if not f:
            sm.append([no, name, "법인" if is_corp else "개인", "", "", "", "자료 없음(읽기 실패)"]); continue
        d = json.load(open(f, encoding="utf-8"))
        name = d.get("card") or name
        R, Q = prep_rows(d["tb"], d["gl"], is_corp, up.get(no), d.get("gisu"))
        old = prev_prep(name)
        ws = wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "", f"{no:03d}{sfx} {name}")[:31])
        ws.append([f"{no}{sfx}. {name} ({'법인' if is_corp else '개인'}) {Y} 결산 — 시산표 기수 {'~'.join(d.get('gisu') or [])}, 읽은 시각 {d['read']}"])
        if old:
            ws.append([f"※ 이 회사는 settlement_prep 결과가 있음 — 그 파일이 우선: {old}"])
        ws.append([])
        ws.append(["1. 세무조정 사항"]); ws.cell(ws.max_row, 1).font = B
        ws.append(["항목", "근거", "장부 현황", "금액(시산표·짐작)", "상태", "할 일"])
        for c in ws[ws.max_row]:
            c.font = B
        for r in R:
            ws.append(list(r))
            if r[4] in COLOR:
                ws.cell(ws.max_row, 5).fill = PatternFill("solid", fgColor=COLOR[r[4]])
            ws.cell(ws.max_row, 4).number_format = "#,##0"
        ws.append([])
        ws.append(["2. 회사에 받을 자료 (회사에 보낼 때 이 표만 — 금액 없음)"]); ws.cell(ws.max_row, 1).font = B
        ws.append(["번호", "구분", "요청 내용", "받음"])
        for c in ws[ws.max_row]:
            c.font = B
        for i, q in enumerate(Q, 1):
            ws.append([i, *q, ""])
        if old:   # settlement_prep 결과를 그대로 붙임(우선) — 금액 칸은 그 파일 값
            ow = openpyxl.load_workbook(old, data_only=True)
            for sh in ("준비상황", "사업장 요청자료"):
                if sh in ow.sheetnames:
                    ws.append([])
                    ws.append([f"3. settlement_prep 결과 '{sh}' ({os.path.basename(old)})"]); ws.cell(ws.max_row, 1).font = B
                    for row in ow[sh].iter_rows(min_row=3, values_only=True):
                        ws.append(list(row))
        for col, w in zip("ABCDEF", (22, 30, 40, 16, 11, 60)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows():
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        cnt = collections.Counter(r[4] for r in R)
        sm.append([f"{no}{sfx}", name, "법인" if is_corp else "개인", cnt["자료 요청"], cnt["확인 필요"], len(Q),
                   " / ".join(x for x in ("settlement_prep 결과 있음" if old else "", "한미: 세무조정·요청자료 포함" if any(x in name for x in DUP_ONLY) else "", note(d, sfx)) if x)])
        expect[ws.title] = (len(R), len(Q))
    for col, w in zip("ABCDEFG", (6, 26, 6, 10, 10, 9, 40)):
        sm.column_dimensions[col].width = w
    dst = os.path.join(cm.DESKTOP, f"결산준비_세무조정_요청자료_{TODAY:%Y%m%d}.xlsx")
    try:
        wb.save(dst)
    except PermissionError:
        dst = dst[:-5] + f"_{datetime.datetime.now():%H%M}.xlsx"; wb.save(dst)
    wb2 = openpyxl.load_workbook(dst)   # 재검사: 시트마다 세무조정 줄·요청 줄 수, 요청 표에 금액 같은 숫자 없음
    bad = []
    for t, (nr, nq) in expect.items():
        v = [list(r) for r in wb2[t].iter_rows(values_only=True)]
        i1 = next(i for i, r in enumerate(v) if r[0] == "1. 세무조정 사항")
        i2 = next(i for i, r in enumerate(v) if str(r[0] or "").startswith("2. 회사에 받을 자료"))
        q = v[i2 + 2:]
        q = q[:next((i for i, r in enumerate(q) if r[0] is None), len(q))]   # 뒤에 붙인 settlement_prep 줄 빼기
        if i2 - i1 - 3 != nr or len(q) != nq or any(isinstance(c, (int, float)) and c >= 1000 for r in q for c in r):
            bad.append(t[:3])
    print(f"저장: {dst}")
    print(f"재검사: 시트 {len(expect)}개, " + ("문제 없음" if not bad else "문제 " + ",".join(bad)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--read", action="store_true")
    ap.add_argument("--rows")
    ap.add_argument("--redo", action="store_true")
    ap.add_argument("--prep", action="store_true", help="결산 준비(세무조정 사항·요청자료) 엑셀")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    T = [t for t in load_targets(parse_rows(a.rows)) if not any(x in t[1] for x in EXCLUDE)]
    if a.read:
        return do_read(T, a.redo)
    if a.prep:
        return build_prep(T)
    build(T)


if __name__ == "__main__":
    main()
