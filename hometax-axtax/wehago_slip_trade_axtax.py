# -*- coding: utf-8 -*-
"""명령: "전표거래처코드" (2026-12-10 사용자 지정, 화면지도 섹션 44, 첫 회사 에이블투앤티포)
위하고 일반전표(SABK0102) 미지급금(25300) 줄 중 거래처가 빈 줄(+잘못 걸린 기관 코드)에 사업소득자 거래처 코드를 건다.
★일반전표만. 매입매출전표·사업소득자료 등 신고한 자료는 읽기만(사용자 지시 2026-12-10).
판정 순서 (사용자가 정한 것):
  ① 적요 '은행+이름**' 의 이름 = 사업소득자등록(SWBU0101) 이름이고 그 이름 거래처 코드가 하나 → '이름'
  ② 이름으로 못 정하면 같은 달 사업소득자료(SWBU0102) 차인지급액(지급−소득세−지방세)이 같은 사람이 하나 → '같은달'
     (적요 이름과 끝 두 글자만 같으면 '같은달(이름 비슷)' — 2026-12-10 장준원→정준원 승인)
  ③ 대변 '사업소득 등 지급' 빈 줄: 그날 사업소득자료 차인액 합 = 줄 금액 → 사람별로 나누기(첫 사람=원래 줄, 나머지 Insert) → '나누기'
  ④ 적요 '은행+이름**' 인데 거래처가 기관(국민연금·공단 등, 은행 '국민' 글자 때문에 잘못 걸림) → 그 사람 코드 '기관코드고침'
  ⑤ 사업소득자인데 거래처가 없음 → --register 때 거래처 칸에 이름 → '거래처등록' 창(이름 같을 때만) 등록(tab) → '등록'
  (선택) --pay-xlsx 인건비.xlsx : 월 시트(10월·11월…) C입금일 E이름 S실지급액, 국민연금 칸 빈 줄 = 사업소득자 → ②에 더함
  빼는 적요: 플리·보증금·대리이체·정산·쿠폰 (사업소득자 아님)
사용: python -I wehago_slip_trade_axtax.py --firm 에이블투앤티포                 미리보기(읽기만) → 바탕화면 상호_전표거래처코드_YYYYMMDD.xlsx
      python -I wehago_slip_trade_axtax.py --firm 에이블투앤티포 --apply [--register] [--max N]
      [--pay-xlsx 파일] [--fresh](사업소득자료 다시 읽기, 기본은 같은 날 캐시)  --selftest
속도: 일반전표는 처음·끝 두 번만 조회, 쓰기는 아래 줄부터(줄 끼워 넣어도 위쪽 줄 번호 안 바뀜). [시간] 줄 출력.
(2026-12-10 23:33 갈라진 세션이 다른 판으로 덮어써서 되살림. 그 판은 debug_explore\\전표거래처코드\\wehago_slip_trade_axtax_갈래판.py)"""
import sys, os, re, json, time, argparse, datetime, collections, unicodedata
from playwright.sync_api import sync_playwright

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "debug_explore", "전표거래처코드")
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
D = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
BANK = r"^(국민|농협|신한|하나|우리|토스|카뱅|케이|기업|부산|대구|경남|광주|전북|제주|금고|새마을|신협|수협|우체국|유안|SC|씨티|산업)"
SKIP = re.compile(r"플리|보증금|대리이체|정산|쿠폰")
ORG = re.compile(r"연금|공단|건강보험|고용|산재|세무서|구청|시청")
T0 = time.time()


def say(s):
    print(f"[{time.time() - T0:5.0f}초] {s}", flush=True)


def key(s):   # 이름 비교용: NFKC·공백·괄호 안 빼고 대문자
    return re.sub(r"\s|\(.*?\)", "", unicodedata.normalize("NFKC", str(s or ""))).upper()


def eng(s):   # 괄호 안 영문: 반(PHAMVANHOANG) → PHAMVANHOANG
    m = re.search(r"\((.*?)\)", unicodedata.normalize("NFKC", str(s or "")))
    return re.sub(r"\s", "", m.group(1)).upper() if m else ""


def amt(r):
    return int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)


def blank(r):
    return not str(r.get("cd_trade") or "").strip()


def remark_name(rm):
    """'국민김은혜**단기 급여' → '김은혜', '농협SAHARBINKU**' → 'SAHARBINKU'. 이름 없으면 ''."""
    s = unicodedata.normalize("NFKC", str(rm or ""))
    if "**" not in s:
        return ""
    s = re.sub(BANK, "", s.split("**")[0]).strip()
    return re.sub(r"\s|\(.*", "", s).upper()


def plan(G, reg, W12, extra=()):
    """G: 일반전표 줄, reg: 사업소득자 이름(key) 집합, W12: {YYYYMMDD: [(이름key, 영문, 차인액)]}, extra: [(YYYYMM, 이름key, 영문, 실지급액)].
    돌려줌: todo [{kind, i(줄 번호), code|name|people, why}], left [(줄, 까닭)]."""
    code = collections.defaultdict(set); ecode = collections.defaultdict(set)
    for r in G:
        c = str(r.get("cd_trade") or "").strip()
        if c and not ORG.search(str(r.get("nm_trade"))):
            code[key(r.get("nm_trade"))].add(c)
            if eng(r.get("nm_trade")): ecode[eng(r.get("nm_trade"))].add(c)
    def code_of(n, e=""):
        cs = code.get(n, set()) or ecode.get(e, set())
        if not cs and n:   # 적요 영문이 잘린 경우: SAHARBINKU → SAHARBINKUMAR
            cs = {c for k_, v in ecode.items() if len(n) >= 6 and k_.startswith(n) for c in v}
        return next(iter(cs)) if len(cs) == 1 else None
    month = collections.defaultdict(lambda: collections.defaultdict(set))
    for day, ps in W12.items():
        for n, e, v in ps: month[day[:6]][v].add((n, e))
    for ym, n, e, v in extra: month[ym][v].add((n, e))
    todo, left = [], []
    for i, r in enumerate(G):
        if r.get("cd_acctit") != "25300" or not r.get("da_date"):
            continue
        rm = str(r.get("nm_remark") or ""); g = str(r.get("ty_gubn")); day = str(r["da_date"])
        nm = remark_name(rm)
        if not blank(r):   # ④ 기관 코드가 사람 줄에 걸린 것
            if nm and ORG.search(str(r.get("nm_trade"))) and not ORG.search(rm):
                c = code_of(nm)
                todo.append(dict(kind="기관코드고침" if c else "등록", i=i, code=c, name=nm, old=str(r.get("cd_trade")).strip(), why=f"거래처 {r.get('nm_trade')} → {nm}"))
            continue
        if SKIP.search(rm):
            left.append((i, "사업소득자 아님(플리·보증금 등)")); continue
        if g == "4" and "사업소득" in rm:   # ③
            ps = W12.get(day, [])
            if not ps or sum(v for *_, v in ps) != amt(r):
                left.append((i, "그날 사업소득자료 합과 다름")); continue
            agg = collections.OrderedDict()
            for n, e, v in ps: agg[(n, e)] = agg.get((n, e), 0) + v
            ppl = [(n, code_of(n, e), v) for (n, e), v in agg.items()]
            miss = [n for n, c, _ in ppl if not c]
            if miss:
                left.append((i, f"거래처 없는 사람 {len(miss)}명 — --register 먼저(그 사람 통장 줄로)")); continue
            todo.append(dict(kind="나누기" if len(ppl) > 1 else "같은달", i=i, people=ppl, code=ppl[0][1], why=f"그날 {len(ppl)}명 합 같음")); continue
        if nm and (key(nm) in reg or code_of(key(nm), nm)):   # ①
            c = code_of(key(nm), nm)
            if c: todo.append(dict(kind="이름", i=i, code=c, name=nm, why="적요 이름"))
            elif key(nm) in reg: todo.append(dict(kind="등록", i=i, code=None, name=nm, old="", why="사업소득자, 거래처 없음"))
            continue
        cand = month[day[:6]].get(amt(r), set())   # ②
        if len(cand) == 1:
            n, e = next(iter(cand)); c = code_of(n, e)
            if not c: left.append((i, "같은달 짝 있으나 거래처 없음")); continue
            if not nm: todo.append(dict(kind="같은달", i=i, code=c, name=n, why="같은 달 차인액 한 사람")); continue
            if key(nm)[-2:] == n[-2:]: todo.append(dict(kind="같은달(이름 비슷)", i=i, code=c, name=n, why=f"적요 {nm}")); continue
            left.append((i, "같은달 짝 이름 다름")); continue
        left.append((i, "짝 없음" if not cand else "같은 금액 사람 여럿"))
    return todo, left


def read_swbu(c, firm, fresh):
    """사업소득자등록 이름 + 사업소득자료 1~이번 달 사람별 지급 → (reg, W12). 같은 날 캐시."""
    os.makedirs(OUT, exist_ok=True)
    cache = os.path.join(OUT, f"{firm}_사업소득_{datetime.date.today():%Y%m%d}.json")
    if os.path.exists(cache) and not fresh:
        j = json.load(open(cache, encoding="utf-8")); say("사업소득자료: 오늘 캐시 씀"); return set(j["reg"]), {k_: [tuple(x) for x in v] for k_, v in j["W"].items()}
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, firm, firm)
    if not sa: raise SystemExit(why)
    reg, W12 = set(), collections.defaultdict(list)
    try:
        for m, t in (("SWBU0101", "사업소득자등록"), ("SWBU0102", "사업소득자료입력")): dc.MARK.setdefault(m, t)
        got = []; sa.on("response", lambda r: got.append(r) if "swbu0101/tab1" in r.url else None)
        dc.nav(sa, "SWBU0101"); sa.wait_for_timeout(3000)
        reg = {key(r["nm_krname"]) for r in got[-1].json()["tab1_data"]}
        dc.nav(sa, "SWBU0102"); sa.wait_for_timeout(2000)
        for m in range(1, datetime.date.today().month + 1):
            sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(800)
            sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(1500)
            with sa.expect_response(lambda r: "swbu0102/left1" in r.url, timeout=15000) as rr:
                sa.get_by_role("button", name="조회", exact=True).click()
            sa.wait_for_timeout(2000)
            lf = rr.value.json()["left"]; det = {}
            if not lf: continue
            dpr = sa.evaluate("devicePixelRatio")
            def step(act):
                try:
                    with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr: act()
                except Exception: return False
                det[re.search(r"cd_buemp=(\d+)", dr.value.url).group(1)] = dr.value.json().get("right_down", []); return True
            step(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
            for _ in range(len(lf) + 2):
                if not step(lambda: sa.keyboard.press("ArrowUp")): break
            for _ in range(len(lf) + 2):
                if len(det) == len(lf) or not step(lambda: sa.keyboard.press("ArrowDown")): break
            if len(det) != len(lf): raise SystemExit(f"{m}월 상세 {len(det)}/{len(lf)}명 — 다 못 읽음, 멈춤")
            for r in lf:
                for x in det[r["cd_buemp"]] or []:
                    W12[x["ym_pay"] + x["dd_pay"]].append((key(r["nm_krname"]), eng(r["nm_krname"]), round(x["am_pay"]) - round(x["am_income"] or 0) - round(x["am_inhabit"] or 0)))
            say(f"사업소득자료 {m}월 {len(lf)}명")
    finally:
        sa.close()
    json.dump(dict(reg=sorted(reg), W=W12), open(cache, "w", encoding="utf-8"), ensure_ascii=False)
    return reg, dict(W12)


def read_pay_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True); out = []
    for sh in wb.sheetnames:
        m = re.fullmatch(r"(\d{1,2})월", sh)
        if not m: continue
        for r in wb[sh].iter_rows(min_row=5, values_only=True):
            if len(r) > 18 and r[4] and isinstance(r[18], (int, float)) and r[13] and not r[9]:
                out.append((f"{datetime.date.today().year}{int(m.group(1)):02d}", key(r[4]), eng(r[4]), round(r[18])))
    return out


def cell_val(sa, i, col):
    return str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get(col) or "").replace(",", "").strip()


def register(sa, i, name, old):
    """거래처 칸에 이름 → '거래처등록' 창(이름 같을 때만) → 등록(tab). 창 없이 들어가면(같은 이름 있음) 그대로."""
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
    v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' ? e.value : null; }")
    if str(v or "").strip().lstrip("0") != str(old).lstrip("0"):
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); raise W.Stop(f"{i}번 줄 거래처 칸 값이 다름 — 멈춤")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(name); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(D).all_inner_texts()
    if not t: return
    if len(t) == 1 and "거래처등록" in t[0] and key(t[0].split("거래처명")[-1].split("취소")[0]) == key(name):
        sa.locator(D).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
        if sa.locator(D).count(): raise W.Stop(f"등록 뒤 창 {sa.locator(D).all_inner_texts()} — 멈춤")
        return
    if t: sa.locator(D).get_by_role("button", name="취소(esc)").click()
    sa.evaluate("() => { try { Grids.getActiveGrid().cancel() } catch (e) {} }")
    raise W.Stop("예상과 다른 창 — 멈춤")


def edit_code(sa, i, old, new):
    """거래처 칸 바꾸기. 편집칸은 코드를 짧게 보여 줌(0000000346 → 00346) — 앞 0 빼고 비교(2026-12-10 확인)."""
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
    v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' ? e.value : null; }")
    if str(v or "").strip().lstrip("0") != str(old).lstrip("0"):
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); raise W.Stop(f"{i}번 줄 거래처 편집칸이 지금 값과 다름 — 멈춤")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(str(new)); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
    if sa.locator(D).count(): raise W.Stop(f"창이 뜸 {sa.locator(D).all_inner_texts()} — 멈춤")


def split(sa, i, r, ppl, acct="253", start=1, ready=False):
    """대변 줄 i 를 사람별로: 원래 줄=첫 사람(거래처·금액), 나머지 Insert(위에 새 줄, 구분4·acct(253 미지급금, 262 미지급비용)·거래처·금액·같은 적요).
    새 줄 금액은 위하고가 채운 남은 차액 = 계산한 남은 금액일 때만.
    이어하기: start=이미 넣은 사람 수, ready=줄 i 에 빈 새 줄이 이미 있음(Insert 생략).
    앞에 넣은 줄도 lineInsert='1' 이 남음(2026-12-11 피티솔루션) — 새 줄은 '줄 i 가 계정 빈 새 줄'로 확인."""
    if start == 1:
        W.edit(sa, i, "cd_trade", "", ppl[0][1])
        W.edit(sa, i, "mn_bungae2", str(amt(r)), ppl[0][2])
    left = amt(r) - sum(v for *_, v in ppl[:start])
    for k, (n, c, v) in enumerate(ppl[start:]):
        if not (ready and k == 0):
            sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
            sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
            if sa.locator(D).count(): raise W.Stop("Insert 뒤 창 — 멈춤")
        g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
        if g[i].get("lineInsert") != "1" or g[i].get("cd_acctit") or str(g[i].get("no_acct")) != str(r["no_acct"]):
            raise W.Stop("새 줄 위치 다름 — 멈춤")
        for col, val in (("ty_gubn", "4"), ("cd_acctit", acct), ("cd_trade", c), ("mn_bungae2", v), ("nm_remark", r.get("nm_remark"))):
            old = cell_val(sa, i, col)
            if col == "mn_bungae2":
                if old != str(left): raise W.Stop("새 줄 미리 채운 금액 ≠ 남은 금액 — 멈춤")
                if old == str(v): continue
            elif (col == "cd_acctit" and old == acct + "00") or old == str(val):
                continue
            W.edit(sa, i, col, old, val)
        left -= v


def verify(G0, G1, todo):
    """끝난 뒤: 줄마다 기대 거래처·금액 확인 + 손댄 전표 차대 같음 + 손 안 댄 줄 그대로."""
    def k_(r): return (r.get("da_date"), str(r.get("no_acct")), r.get("cd_acctit"), str(r.get("ty_gubn")), r.get("nm_remark"))
    bad = []
    for t in todo:
        r = G0[t["i"]]
        same = [g for g in G1 if k_(g) == k_(r)]
        if t["kind"] == "나누기":
            got = sorted((str(g.get("cd_trade")).strip(), amt(g)) for g in same)
            if got != sorted((c, v) for _, c, v in t["people"]): bad.append((t, "나눈 줄 다름"))
        elif not any(str(g.get("cd_trade")).strip() == (t.get("code") or str(g.get("cd_trade")).strip()) and amt(g) == amt(r) and not blank(g) for g in same):
            bad.append((t, "거래처 안 들어감"))
    slips = {(G0[t["i"]]["da_date"], str(G0[t["i"]]["no_acct"])) for t in todo}
    for d_, n_ in slips:
        S = [g for g in G1 if g.get("da_date") == d_ and str(g.get("no_acct")) == n_]
        if sum(amt(g) for g in S if str(g["ty_gubn"]) in "13") != sum(amt(g) for g in S if str(g["ty_gubn"]) in "24"): bad.append(((d_, n_), "차대 다름"))
    rest0 = collections.Counter((k_(r), amt(r), str(r.get("cd_trade")).strip()) for r in G0 if (r.get("da_date"), str(r.get("no_acct"))) not in slips and r.get("da_date"))
    rest1 = collections.Counter((k_(r), amt(r), str(r.get("cd_trade")).strip()) for r in G1 if (r.get("da_date"), str(r.get("no_acct"))) not in slips and r.get("da_date"))
    if rest0 != rest1: bad.append(("다른 전표", f"손 안 댄 전표가 바뀜 {sum((rest0 - rest1).values())}줄 — 다른 사람이 고쳤는지 확인"))
    return bad


def save_xlsx(firm, G, todo, left, done=None):
    import openpyxl
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "넣을줄"
    ws.append(["날짜", "전표", "구분", "적요", "금액", "판정", "넣을 거래처", "코드", "근거", "결과"])
    for t in todo:
        r = G[t["i"]]
        who = ", ".join(n for n, *_ in t["people"]) if t.get("people") else t.get("name")
        ws.append([r["da_date"], r["no_acct"], "차변" if str(r["ty_gubn"]) == "3" else "대변", r.get("nm_remark"), amt(r), t["kind"], who, t.get("code") or "(새로 등록)", t["why"], (done or {}).get(t["i"], "")])
    w2 = wb.create_sheet("남은줄"); w2.append(["날짜", "전표", "구분", "적요", "금액", "까닭"])
    for i, why in left:
        r = G[i]; w2.append([r["da_date"], r["no_acct"], "차변" if str(r["ty_gubn"]) == "3" else "대변", r.get("nm_remark"), amt(r), why])
    for s in (ws, w2):
        for row in s.iter_rows(min_row=2):
            row[4].number_format = "#,##0"
            if s is ws and row[5].value != "이름": row[5].fill = PatternFill("solid", fgColor="FFF2CC")
    p = os.path.join(DESK, f"{firm}_전표거래처코드_{datetime.date.today():%Y%m%d}.xlsx"); wb.save(p)
    chk = openpyxl.load_workbook(p, read_only=True)
    assert chk["넣을줄"].max_row - 1 == len(todo) and chk["남은줄"].max_row - 1 == len(left), "저장 뒤 재검사 줄 수 다름"
    return p


def selftest():
    G = [dict(da_date=20261102, no_acct=1, cd_acctit="25300", ty_gubn="3", nm_remark="하나홍길동**단기 급여", mn_bungae1=100, cd_trade=""),
         dict(da_date=20261102, no_acct=2, cd_acctit="25300", ty_gubn="3", nm_remark="국민김철수**단기 급여", mn_bungae1=200, cd_trade="0000000346", nm_trade="국민연금"),
         dict(da_date=20261102, no_acct=3, cd_acctit="25300", ty_gubn="4", nm_remark="사업소득 등 지급", mn_bungae2=300, cd_trade=""),
         dict(da_date=20261103, no_acct=4, cd_acctit="25300", ty_gubn="3", nm_remark="카뱅장준원**단기 급여", mn_bungae1=55, cd_trade=""),
         dict(da_date=20261103, no_acct=5, cd_acctit="25300", ty_gubn="3", nm_remark="부산박철**플리 정산", mn_bungae1=9, cd_trade=""),
         dict(da_date=20260101, no_acct=9, cd_acctit="25300", ty_gubn="4", nm_remark="x", cd_trade="0000000001", nm_trade="홍길동"),
         dict(da_date=20260101, no_acct=9, cd_acctit="25300", ty_gubn="4", nm_remark="x", cd_trade="0000000002", nm_trade="김철수"),
         dict(da_date=20260101, no_acct=9, cd_acctit="25300", ty_gubn="4", nm_remark="x", cd_trade="0000000003", nm_trade="정준원")]
    W12 = {"20261102": [("홍길동", "", 100), ("김철수", "", 200)], "20261110": [("정준원", "", 55)]}
    todo, left = plan(G, {"홍길동", "김철수", "정준원"}, W12)
    got = {t["i"]: (t["kind"], t.get("code")) for t in todo}
    assert got[0] == ("이름", "0000000001"), got
    assert got[1] == ("기관코드고침", "0000000002"), got
    assert got[2][0] == "나누기" and todo[2]["people"] == [("홍길동", "0000000001", 100), ("김철수", "0000000002", 200)], todo[2]
    assert got[3] == ("같은달(이름 비슷)", "0000000003"), got
    assert dict(left)[4].startswith("사업소득자 아님")
    assert remark_name("농협SAHARBINKU**단기 급여") == "SAHARBINKU" and remark_name("사업소득 등 지급") == ""
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", default="에이블투앤티포"); ap.add_argument("--apply", action="store_true"); ap.add_argument("--register", action="store_true")
    ap.add_argument("--max", type=int); ap.add_argument("--pay-xlsx"); ap.add_argument("--fresh", action="store_true"); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest: return selftest()
    W.FIRM = a.firm
    today = datetime.date.today()
    with sync_playwright() as pw:
        c = pw.chromium.connect_over_cdp(CDP).contexts[0]
        reg, W12 = read_swbu(c, a.firm, a.fresh)
        extra = read_pay_xlsx(a.pay_xlsx) if a.pay_xlsx else []
        sa = W.open_slip(c)
        G = W.show_period(sa, "0101", f"{today:%m%d}")
        if not G:   # 앞 실행이 편집 중 멈추면 첫 조회가 빈 채로 올 때가 있음(2026-12-10) — 한 번 더
            sa.wait_for_timeout(2000); G = W.show_period(sa, "0101", f"{today:%m%d}")
        if not G: raise SystemExit("일반전표 0줄 — 조회 실패, 멈춤")
        say(f"일반전표 {len(G)}줄")
        os.makedirs(OUT, exist_ok=True)
        json.dump(G, open(os.path.join(OUT, f"{a.firm}_일반전표_{today:%Y%m%d}_{time.strftime('%H%M')}_전.json"), "w", encoding="utf-8"), ensure_ascii=False)
        todo, left = plan(G, reg, W12, extra)
        if not a.register:
            left += [(t["i"], "사업소득자 거래처 없음 — --register 로 등록") for t in todo if t["kind"] == "등록"]
            todo = [t for t in todo if t["kind"] != "등록"]
        say(f"판정: {dict(collections.Counter(t['kind'] for t in todo))}, 남은줄 {dict(collections.Counter(w for _, w in left))}")
        if not a.apply:
            p = save_xlsx(a.firm, G, todo, left); say(f"미리보기 저장·재검사: {p}"); return
        todo = sorted(todo, key=lambda t: -t["i"])[: a.max] if a.max else sorted(todo, key=lambda t: -t["i"])   # 아래 줄부터 — Insert 해도 위 줄 번호 그대로
        done = {}
        for t in todo:
            r = G[t["i"]]
            try:
                if t["kind"] == "나누기": split(sa, t["i"], r, t["people"])
                elif t["kind"] == "등록": register(sa, t["i"], t["name"], t.get("old", ""))
                else: edit_code(sa, t["i"], t.get("old", ""), t["code"])
                done[t["i"]] = "넣음"
            except W.Stop as e:
                done[t["i"]] = f"멈춤: {e}"; say(f"{r['da_date']} {r['no_acct']} 멈춤 — {e}"); break
        sa.wait_for_timeout(1500)
        G1 = W.show_period(sa, "0101", f"{today:%m%d}")
        if not G1: sa.wait_for_timeout(2000); G1 = W.show_period(sa, "0101", f"{today:%m%d}")
        json.dump(G1, open(os.path.join(OUT, f"{a.firm}_일반전표_{today:%Y%m%d}_{time.strftime('%H%M')}_후.json"), "w", encoding="utf-8"), ensure_ascii=False)
        bad = verify(G, G1, [t for t in todo if done.get(t["i"]) == "넣음"])
        for t in todo:
            if done.get(t["i"]) == "넣음": done[t["i"]] = "재조회 같음"
        for b in bad:
            if isinstance(b[0], dict): done[b[0]["i"]] = f"★{b[1]}"
        p = save_xlsx(a.firm, G, todo, left, done)
        say(f"넣음 {sum(v == '재조회 같음' for v in done.values())}줄, 문제 {len(bad)} {[b[1] for b in bad]}, 결과: {p}")
        say(f"[시간] 전체 {time.time() - T0:.0f}초")


if __name__ == "__main__":
    main()
