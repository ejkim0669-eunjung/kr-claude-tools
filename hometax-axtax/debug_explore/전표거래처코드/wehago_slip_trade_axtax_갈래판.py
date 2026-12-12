# -*- coding: utf-8 -*-
"""명령: "전표거래처코드" (2026-12-10 사용자 지정, 화면지도 섹션 44)
위하고 일반전표(SABK0102) 미지급금(25300) 줄 중 사업소득자 지급과 관련된 줄에 거래처 코드를 건다. 에이블투앤티포에서 만든 순서를 한 번에.
  ① 공단 오인: 통장 적요 '국민홍길동**…'(국민=국민은행)인데 국민연금·건강보험·고용보험 코드가 붙은 차변 줄 → 그 사람 코드
  ② 이름: 거래처 빈 차변 줄 적요의 은행 뒤 이름이 사업소득자(SWBU0101 등록·사업소득자료·인건비 엑셀)면 → 그 사람 코드(없으면 거래처 새로 등록)
  ③ 금액: 이름이 안 맞는 빈 차변 줄 금액 = 같은 달 사업소득자 한 사람의 차인지급액(그 금액인 사람이 하나)이면 → 그 사람 코드
  ④ 대변: '사업소득' 계상 전표의 거래처 빈 미지급금 대변 줄 → 그날 사람별(사업소득자료 → 인건비 엑셀 → 둘 섞기 순, 합이 같을 때만)로 줄 나누기.
     한 사람이면 코드만. 사람 코드가 없으면 그 자리에서 거래처 등록.
  손대지 않음: 매입매출전표·사업소득자료(원천세 신고 근거), 플리·보증금·대리이체 등 사업소득자 아닌 줄, 합이 안 맞는 계상 전표.
사용: python -I wehago_slip_trade_axtax.py --firm 상호 [--months 10,11] [--excel "월별 인건비.xlsx"]          미리보기(읽기만) → 바탕화면 엑셀
      python -I wehago_slip_trade_axtax.py --firm 상호 [--months ..] [--excel ..] --apply [--max N]          고치기(같은 날 미리보기 자료 다시 씀, --fresh=새로)
  --months 생략 = 1월~이번 달. 인건비 엑셀은 'N월' 시트, C입금일(10.06) E이름 J국민연금(빈칸=사업소득자) N소득세 S실지급액.
쓰기는 칸마다 편집칸이 지금 값일 때만(W.edit), 거래처 등록은 '거래처등록' 창 이름이 같을 때만, 줄 나누기는 위하고가 미리 채운 차액이 남은 금액과 같을 때만.
고칠 때는 그 달만 조회(1년치 4천 줄은 Insert 뒤 그리드가 다시 읽혀 줄 번호가 어긋남). 전표마다 재조회 대조. Esc 안 씀. 상호·금액은 결과 파일에만."""
import sys, os, re, json, time, datetime, calendar, argparse, collections, itertools, unicodedata
from playwright.sync_api import sync_playwright

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc

sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "전표거래처코드")
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
D = ".WSC_LUXConfirm:visible, .WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
ACCT = "25300"
GONGDAN = ("국민연금", "건강보험", "고용보험")
BANKS = ("카카오뱅크", "카뱅", "케이뱅크", "케이", "토스", "국민", "농협", "신한", "우리", "하나", "기업", "부산", "경남", "대구", "광주", "전북", "제주",
         "금고", "새마을", "우체국", "수협", "유안", "SC", "씨티", "산업", "iM", "IM")
NOT_SAUP = re.compile(r"플리|보증금|대리이체|식품|임대|피아크")   # 사업소득 지급이 아닌 통장 줄(에이블투앤티포 2026-12-10)
T0 = time.time()
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
dc.MARK.setdefault("SWBU0101", "사업소득자등록")


def say(s):
    print(f"[{time.time() - T0:5.0f}초] {s}", flush=True)


def key(s):
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s or ""))).upper()


def base(s):
    """'반 (PHAM VAN HOANG)' → ('반', 'PHAMVANHOANG') 한글 부분·괄호 안."""
    k = key(s); m = re.match(r"^(.*?)\((.*)\)$", k)
    return (m.group(1), m.group(2)) if m else (k, "")


def amt(r):
    return int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)


def remark_name(rm):
    """통장 적요 '카뱅김민기**단기 급여' → '김민기'. 은행 머리 없거나 '**' 없으면 앞부분 그대로."""
    head = key(str(rm or "").split("**")[0])
    for b in sorted(BANKS, key=len, reverse=True):
        if head.startswith(key(b)) and len(head) > len(key(b)):
            return head[len(key(b)):]
    return head


def same_person(rn, name):
    """적요 이름(은행 칸이 잘려 앞 10자 남짓)과 사람 이름이 같은 사람인지: 한글 이름 같음, 또는 영문(괄호 안) 앞 8자 같음."""
    k, e = base(name)
    rn = re.sub(r"\(.*", "", rn)
    return (k and rn == k) or (e and len(rn) >= 6 and (e.startswith(rn[:8]) or rn.startswith(e[:8])))


def selftest():
    assert remark_name("카뱅김민기**단기　급여") == "김민기"
    assert remark_name("농협SAHARBINKU**단기 급여") == "SAHARBINKU"
    assert remark_name("국민김유선(단비**보증금 반환") == "김유선(단비"
    assert remark_name("정정선**단기 급여") == "정정선"
    assert same_person("SAHARBINKU", "아르빈(SAHARBINKUMAR)") and same_person("김민기", "김민기") and not same_person("김민", "김민기")
    assert base("반 (PHAM VAN HOANG)") == ("반", "PHAMVANHOANG")
    print("selftest 통과")


# ---------- 읽기 ----------
def show_month(sa, y, m):
    """그 달 일반전표 — 줄 수가 두 번 같을 때까지 기다림(show_period 3.5초로는 덜 올라올 때가 있음)."""
    G = W.show_period(sa, f"{m:02d}01", f"{m:02d}{calendar.monthrange(y, m)[1]}"); n = -1
    for _ in range(20):
        if len(G) == n and n > 0:
            return [g for g in G if g.get("da_date")]
        n = len(G); sa.wait_for_timeout(1500)
        G = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    raise W.Stop("조회 줄 수가 멈추지 않음")


def read_swbu(c, firm, months, cache):
    """사업소득자등록 이름들 + 사업소득자료 지급월별 사람 상세(지급일·지급·세금). 같은 날 캐시."""
    if os.path.exists(cache):
        j = json.load(open(cache, encoding="utf-8"))
        if set(map(str, months)) <= set(j["det"]):
            return j
    j = json.load(open(cache, encoding="utf-8")) if os.path.exists(cache) else {"reg": [], "det": {}}
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, firm, firm)
    if not sa:
        raise W.Stop(why)
    try:
        got = []; sa.on("response", lambda r: got.append(r) if "swbu0101/tab1" in r.url else None)
        dc.nav(sa, "SWBU0101"); sa.wait_for_timeout(3000)
        if got:
            j["reg"] = [r["nm_krname"] for r in got[-1].json().get("tab1_data", [])]
        dc.nav(sa, "SWBU0102"); sa.wait_for_timeout(2000)
        for m in months:
            if str(m) in j["det"]:
                continue
            sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
            sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
            with sa.expect_response(lambda r: "swbu0102/left1" in r.url, timeout=15000) as rr:
                sa.get_by_role("button", name="조회", exact=True).click()
            sa.wait_for_timeout(2000)
            left = rr.value.json()["left"]; dpr = sa.evaluate("devicePixelRatio"); det = {}

            def step(act):
                try:
                    with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr:
                        act()
                except Exception:
                    return False
                sa.wait_for_timeout(300)
                det[re.search(r"cd_buemp=(\d+)", dr.value.url).group(1)] = dr.value.json().get("right_down", [])
                return True
            if left:
                step(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
                for _ in range(len(left) + 2):
                    if not step(lambda: sa.keyboard.press("ArrowUp")): break
                for _ in range(len(left) + 2):
                    if len(det) == len(left) or not step(lambda: sa.keyboard.press("ArrowDown")): break
            if len(det) != len(left):
                raise W.Stop(f"사업소득자료 {m}월 상세 {len(det)}/{len(left)}명만 읽음")
            j["det"][str(m)] = [dict(name=r["nm_krname"], day=x["ym_pay"] + x["dd_pay"],
                                     net=round(x["am_pay"]) - round(x["am_income"] or 0) - round(x["am_inhabit"] or 0), pay=round(x["am_pay"]))
                                for r in left for x in (det.get(r["cd_buemp"]) or [])]
            say(f"사업소득자료 {m}월 {len(left)}명")
            json.dump(j, open(cache, "w", encoding="utf-8"), ensure_ascii=False)
    finally:
        sa.close()
    return j


def read_excel(path, y):
    """인건비 엑셀 'N월' 시트 사업소득자 줄(국민연금 빈칸·소득세 있음) → [dict(name, day, net, pay)]."""
    if not path:
        return []
    import openpyxl, warnings
    warnings.filterwarnings("ignore")
    wb = openpyxl.load_workbook(path, data_only=True); out = []
    for sh in wb.sheetnames:
        mm = re.fullmatch(r"(\d{1,2})월", sh.strip())
        if not mm:
            continue
        for r in wb[sh].iter_rows(min_row=5, values_only=True):
            if len(r) < 19 or not r[4] or not isinstance(r[18], (int, float)) or not r[13] or r[9]:
                continue
            dd = re.match(r"(\d{1,2})\.(\d{1,2})", str(r[2] or ""))
            day = f"{y}{int(dd.group(1)):02d}{int(dd.group(2)):02d}" if dd else ""
            out.append(dict(name=str(r[4]).strip(), day=day, month=int(mm.group(1)), net=round(r[18]), pay=round(r[5]) if isinstance(r[5], (int, float)) else 0))
    return out


# ---------- 계획 ----------
def plan(G, swbu, excel):
    code = collections.defaultdict(set)
    for r in G:
        c = str(r.get("cd_trade") or "").strip()
        if c and not any(g in str(r.get("nm_trade")) for g in GONGDAN):
            code[key(r.get("nm_trade"))].add(c)

    def code_of(name):
        k, e = base(name)
        cs = code.get(key(name)) or code.get(k) or set()
        if not cs and e:
            cs = {c for n, s in code.items() if base(n)[1] == e for c in s}
        return next(iter(cs)) if len(cs) == 1 else ("여럿" if cs else None)

    people = {key(n): n for n in swbu["reg"]}
    for x in [p for v in swbu["det"].values() for p in v] + excel:
        people.setdefault(key(x["name"]), x["name"])
    byday = collections.defaultdict(list); bymon = collections.defaultdict(list)
    for v in swbu["det"].values():
        for p in v:
            byday[("자료", p["day"])].append(p); bymon[p["day"][:6]].append(p)
    for p in excel:
        if p["day"]: byday[("엑셀", p["day"])].append(p)
        bymon[f"{p['day'][:4] or 'x'}{p['month']:02d}"].append(p)
    S = collections.defaultdict(list)
    for r in G:
        S[(r["da_date"], str(r["no_acct"]))].append(r)
    accrual = {k for k, ls in S.items() if any("사업소득" in str(l.get("nm_remark")) and l["cd_acctit"] == "25400" for l in ls)}
    todo = []
    for r in G:
        if r["cd_acctit"] != ACCT:
            continue
        rm, cd, sk = str(r.get("nm_remark") or ""), str(r.get("cd_trade") or "").strip(), (r["da_date"], str(r["no_acct"]))
        row = dict(date=r["da_date"], no=str(r["no_acct"]), gubn=str(r["ty_gubn"]), remark=rm, amt=amt(r), old=cd, trade=r.get("nm_trade"))
        if str(r["ty_gubn"]) in "13":
            if cd and not any(g in str(r.get("nm_trade")) for g in GONGDAN):
                continue
            if cd and "**" not in rm and not rm.startswith("국민"):
                continue
            if NOT_SAUP.search(rm):
                continue
            rn = remark_name(rm)
            hit = [n for n in people.values() if same_person(rn, n)]
            if len(hit) == 1:
                c = code_of(hit[0])
                todo.append({**row, "kind": "공단오인" if cd else "이름", "people": [(hit[0], c if c != "여럿" else None, amt(r))],
                             "why": "코드 여럿 — 사람" if c == "여럿" else ("새로 등록" if c is None else "")})
                continue
            if cd:
                continue
            ms = [p for p in bymon[str(r["da_date"])[:6]] if p["net"] == amt(r)]
            names = {key(p["name"]) for p in ms}
            if len(names) == 1 and (not re.search(r"[가-힣A-Z]{2,}\*\*", rm) or same_person(rn, ms[0]["name"]) or rn[-2:] == key(ms[0]["name"])[-2:]):
                c = code_of(ms[0]["name"])
                if c and c != "여럿":
                    todo.append({**row, "kind": "금액", "people": [(ms[0]["name"], c, amt(r))], "why": "같은 달 차인지급액 한 사람"})
        elif not cd and sk in accrual:
            day = str(r["da_date"]); A = amt(r)
            sw, ex = byday.get(("자료", day), []), byday.get(("엑셀", day), [])
            cand = [("사업소득자료", sw), ("인건비 엑셀", ex),
                    ("섞기", sw + [p for p in ex if key(p["name"]) not in {key(q["name"]) for q in sw}])]
            pick = next(((w, ps) for w, ps in cand if ps and sum(p["net"] for p in ps) == A), None)
            cost = sum(amt(l) for l in S[sk] if l["cd_acctit"] != ACCT and str(l["ty_gubn"]) in "13")
            if not pick:
                one = {key(p["name"]): p for p in sw + ex}
                if len(one) == 1 and next(iter(one.values()))["pay"] == cost:
                    pick = ("지급총액 한 사람", [dict(next(iter(one.values())), net=A)])
            if not pick:
                todo.append({**row, "kind": "대변", "people": [], "why": "그날 사람 합이 전표와 다름 — 남김"}); continue
            agg = collections.OrderedDict()
            for p in pick[1]:
                agg[key(p["name"])] = (p["name"], agg.get(key(p["name"]), ("", 0))[1] + p["net"])
            ppl = []
            for n, v in agg.values():
                c = code_of(n)
                ppl.append((n, c if c != "여럿" else "여럿", v))
            bad = [n for n, c, v in ppl if c == "여럿"]
            todo.append({**row, "kind": "대변", "people": [] if bad else ppl, "why": f"코드 여럿 {bad} — 남김" if bad else pick[0]})
    return todo


# ---------- 쓰기 ----------
def reg_edit(sa, i, old, name):
    """거래처 칸에 이름 → '거래처등록' 창(이름 같을 때만) → 등록(tab)."""
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
    v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' ? e.value : null; }")
    if str(v or "").strip() != str(old):
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); raise W.Stop("거래처 편집칸 값이 지금 값과 다름")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(name); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(D).all_inner_texts()
    if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == name):
        if t: sa.locator(D).get_by_role("button", name="취소(esc)").first.click()
        sa.evaluate("()=>{try{Grids.getActiveGrid().cancel()}catch(e){}}"); raise W.Stop(f"{name} 등록 창이 예상과 다름")
    sa.locator(D).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
    if sa.locator(D).count():
        raise W.Stop(f"등록 뒤 창 {sa.locator(D).all_inner_texts()}")


def put_code(sa, i, old, name, code):
    if code:
        W.edit(sa, i, "cd_trade", old, code)
    else:
        reg_edit(sa, i, old, name)


def cur(sa, i, c):
    return str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get(c) or "").replace(",", "").strip()


def find(G, t, old):
    return [i for i, g in enumerate(G) if g.get("da_date") == t["date"] and str(g.get("no_acct")) == t["no"] and g["cd_acctit"] == ACCT
            and str(g["ty_gubn"]) == t["gubn"] and str(g.get("cd_trade") or "").strip() == old and g.get("nm_remark") == t["remark"] and amt(g) == t["amt"]]


def check(G, t):
    S = [g for g in G if g.get("da_date") == t["date"] and str(g.get("no_acct")) == t["no"]]
    rows = [(str(g.get("cd_trade") or "").strip(), base(g.get("nm_trade"))[0], amt(g)) for g in S if g["cd_acctit"] == ACCT and str(g["ty_gubn"]) == t["gubn"]
            and g.get("nm_remark") == t["remark"]]
    ok = all(r[0] for r in rows)
    for n, c, v in t["people"]:
        h = [r for r in rows if r[2] == v and (r[0] == c if c else r[1] == base(n)[0])]
        if not h: return False
        rows.remove(h[0])
    dr = sum(amt(g) for g in S if str(g["ty_gubn"]) in "13"); cr = sum(amt(g) for g in S if str(g["ty_gubn"]) in "24")
    return ok and dr == cr


def apply_one(sa, y, t):
    m = int(str(t["date"])[4:6]); G = show_month(sa, y, m); ppl = t["people"]
    h = find(G, t, t["old"])
    if len(h) != 1:
        return f"맞는 줄 {len(h)}개 — 건너뜀"
    i = h[0]; n0, c0, v0 = ppl[0]
    put_code(sa, i, t["old"], n0, c0)
    if len(ppl) > 1:
        W.edit(sa, i, "mn_bungae2", str(t["amt"]), v0)
        left = t["amt"] - v0
        for n, c, v in ppl[1:]:
            sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
            sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
            g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
            new = [j for j, r in enumerate(g) if r.get("lineInsert") == "1"]
            if sa.locator(D).count() or new != [i] or str(g[i].get("no_acct")) != t["no"]:
                raise W.Stop(f"새 줄 위치 {new} — 멈춤(전표 차액 남음, 사람 확인)")
            for col, val in (("ty_gubn", "4"), ("cd_acctit", "253"), ("cd_trade", c), ("mn_bungae2", v), ("nm_remark", t["remark"])):
                old = cur(sa, i, col)
                if col == "mn_bungae2":
                    if old != str(left): raise W.Stop("새 줄 미리 채운 금액이 남은 금액과 다름")
                    if old == str(v): continue
                elif (col == "cd_acctit" and old == ACCT) or (col != "cd_trade" and old == str(val)) or (col == "cd_trade" and c and old == c):
                    continue
                if col == "cd_trade": put_code(sa, i, old, n, c); continue
                W.edit(sa, i, col, old, val)
            left -= v
    sa.wait_for_timeout(1500)
    return "재조회 같음" if check(show_month(sa, y, m), t) else "★재조회 다름 — 멈춤"


def save_xlsx(todo, firm, path):
    import openpyxl
    from openpyxl.styles import PatternFill, Font
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "전표거래처코드"
    ws.append(["날짜", "전표", "구분", "적요", "줄 금액", "지금 거래처", "종류", "사람(코드·금액)", "처리", "근거"])
    for t in todo:
        do = "남김" if not t["people"] or "사람" in t["why"] else "넣기"
        ws.append([t["date"], t["no"], {"3": "차변", "4": "대변"}.get(t["gubn"], t["gubn"]), t["remark"], t["amt"], t["trade"] or "", t["kind"],
                   " / ".join(f"{n}:{c or '새로등록'}:{v:,}" for n, c, v in t["people"]), do, t["why"]])
        if do == "남김":
            for x in ws[ws.max_row]: x.fill = PatternFill("solid", fgColor="FFF2CC")
    for x in ws[1]: x.font = Font(bold=True)
    for col, wdt in zip("ABCDEFGHIJ", [10, 6, 6, 30, 12, 16, 8, 60, 6, 30]): ws.column_dimensions[col].width = wdt
    wb.save(path)
    back = openpyxl.load_workbook(path).active
    assert back.max_row - 1 == len(todo), "저장 뒤 재검사: 줄 수 다름"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm"); ap.add_argument("--months"); ap.add_argument("--excel"); ap.add_argument("--year", type=int, default=datetime.date.today().year)
    ap.add_argument("--apply", action="store_true"); ap.add_argument("--max", type=int); ap.add_argument("--fresh", action="store_true"); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    selftest()
    W.FIRM = a.firm; y = a.year; today = datetime.date.today().strftime("%Y%m%d")
    months = [int(x) for x in a.months.split(",")] if a.months else list(range(1, datetime.date.today().month + 1))
    os.makedirs(OUT, exist_ok=True)
    pf = os.path.join(OUT, f"계획_{a.firm}_{today}.json")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        if a.apply and os.path.exists(pf) and not a.fresh:
            todo = json.load(open(pf, encoding="utf-8")); say(f"같은 날 미리보기 계획 다시 씀 ({len(todo)}줄)")
        else:
            sa = W.open_slip(c); G = []
            for m in months:
                G += show_month(sa, y, m)
            say(f"일반전표 {len(G)}줄 ({months[0]}~{months[-1]}월)")
            swbu = read_swbu(c, a.firm, months, os.path.join(OUT, f"사업소득자료_{a.firm}_{today}.json"))
            excel = read_excel(a.excel, y)
            say(f"사업소득자 등록 {len(swbu['reg'])}명, 인건비 엑셀 {len(excel)}줄")
            todo = plan(G, swbu, excel)
            json.dump(todo, open(pf, "w", encoding="utf-8"), ensure_ascii=False)
            path = os.path.join(DESK, f"전표거래처코드_{a.firm}_{today}.xlsx")
            save_xlsx(todo, a.firm, path)
            cnt = collections.Counter((t["kind"], "남김" if not t["people"] or "사람" in t["why"] else "넣기") for t in todo)
            say(f"미리보기: {dict(cnt)} → {path} (저장 뒤 재검사 통과)")
        if a.apply:
            go = [t for t in todo if t["people"] and "사람" not in t["why"]][:a.max]
            sa = W.open_slip(c); res = collections.Counter()
            for t in go:
                r = apply_one(sa, y, t); res[r.split(" —")[0]] += 1
                print(f"  {t['date']} {t['no']} {t['kind']} {len(t['people'])}명: {r}", flush=True)
                if r.startswith("★"):
                    break
            say(f"고치기 끝: {dict(res)}")
    say("[시간] 끝")


if __name__ == "__main__":
    main()
