"""3만원 초과 비용 '3.명세서제출제외' + 제출제외대상 내역(코드 15~35) — 전년도 표시를 읽어 올해 일반전표에 (화면지도 섹션 72)
  (인자 없음)              미리보기 엑셀(바탕화면) — 전년도 같은 줄의 코드로 올해 줄 판정, 위하고 안 씀
  --apply --rows 32 [--max 1]  ★쓰기(사람 승인 뒤, 회사 하나씩): 올해 전표를 다시 읽어 판정 '표시' 두 가지만 저장 → 재조회 대조 + 코드 되읽기
  --card --rows 33 [--apply] [--max 1]  카드(88)·현금영수증(89) 자동전표인데 관리가 풀린(0.부·1.해당없음) 3만원 초과 비용 줄 → 앞 칸 1.카드 / 2.현금영수증
  --selftest              판정 자체 검사
  --read [--rows 33,32]   전년도 일반전표 + 표시된 줄의 제외코드 읽기(저장 요청은 막음, 끝나면 올해 기수로 되돌림)
"""
import argparse, contextlib, datetime, json, os, re, sys, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm
import wehago_book_check_axtax as B
import wehago_research_salary_axtax as W
import wehago_invest_check_axtax as V

Y = datetime.date.today().year
DATA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "제출제외")
SUNG = {3, 25, 48, 51, 53, 72, 85}   # 성실신고확인대상 — 2024·2025귀속 종소세 폴더의 박영순·허장원 사업장, 72 는 사용자 확인(2026-12-24)
MAYBE = {69}                 # 올해 매출이 성실신고 기준 근처(업태 글자 판정, 짐작) — 사람 확인
SKIP = {41, 42, 120}             # 플레이모도 2곳, 위하고 '회계' 카드 없는 곳
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
CELL = """(i)=>{const e=document.querySelector('#sabk0102GridTop'), g=Grids.getActiveGrid(), w=e.clientWidth, H=[];
for(let x=w-120;x<w;x+=5)for(let y=20;y<e.clientHeight;y+=3){const r=g.mouseToIndex(x,y);if(r&&r.dataRow===i&&r.fieldName==='gj_gubun')H.push([x,y])}
if(!H.length)return null;const m=k=>{const v=H.map(h=>h[k]);return (Math.min(...v)+Math.max(...v))/2};return [m(0),m(1)]}"""


def targets(rows=None):
    return [t for t in B.load_targets(None) if t[0] not in SKIP and (B.corp(t[2]) or t[0] in SUNG | MAYBE) and (not rows or t[0] in rows)]


@contextlib.contextmanager
def lock():
    """위하고 메인 검색칸은 하나 — 두 개를 같이 돌릴 때 회사 여는 동안만 번갈아"""
    f = os.path.join(DATA, "open.lock")
    for _ in range(240):
        try:
            os.close(os.open(f, os.O_CREAT | os.O_EXCL)); break
        except FileExistsError:
            if time.time() - os.path.getmtime(f) > 120:
                os.remove(f)
            time.sleep(0.5)
    else:
        raise cm.Fail("회사 여는 차례를 못 받음")
    try:
        yield
    finally:
        os.remove(f)


def shut(sa):
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click(); sa.wait_for_timeout(300)


def right_firm(sa, name):
    """열린 탭이 그 회사인가 — 검색칸을 다른 작업과 같이 쓰면 딴 회사가 열릴 수 있다"""
    k = lambda t: re.sub(r"\(주\)|주식회사|유한회사|[()㈜\s]", "", __import__("unicodedata").normalize("NFKC", t))
    n, h = k(name), k(sa.locator("body").inner_text()[:60])
    if n[:4] not in h:
        raise SystemExit(f"열린 회사가 {name} 아님 — 중단")


def slip_screen(sa):
    m = sa.locator("a#menu_2")
    if m.count() and m.first.is_visible():
        m.first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#SABK0102").filter(visible=True).first.click()
    else:
        sa.evaluate("()=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,'SABK0102')}")
    try:
        sa.wait_for_url(re.compile("SABK0102"), timeout=30000)
    except Exception:
        raise cm.Fail("일반전표입력으로 못 옮김")
    sa.wait_for_timeout(5000); shut(sa)


def pick_row(sa, i):
    """i 줄 관리 칸을 눌러 고른다 — 커서가 늦게 옮겨가면 다시(저장 없음)"""
    for _ in range(4):
        settle(sa)
        sa.evaluate(f"()=>{{const g=Grids.getActiveGrid();g.setCurrent({{dataRow:{i},column:'gj_gubun'}})}}"); settle(sa)
        xy = sa.evaluate(CELL, i)
        if not xy:
            continue
        sa.locator("#sabk0102GridTop").click(position={"x": xy[0], "y": xy[1]}); settle(sa)
        if sa.evaluate("()=>Grids.getActiveGrid().getCurrent().dataRow") == i:
            return
    raise cm.Fail(f"{i}번 줄이 안 골라짐")


def open_popup(sa, i, sq, pick="3"):
    """i 줄 관리 칸 → 구분 칸 pick → 창. 돌려줌 = (창, 지금 저장된 no_except).
    이미 3인 줄은 3을 다시 골라도 창이 안 떠서, 읽을 때는 2(영수증수취 창)로 연다 — 저장을 막고 취소로 닫을 것."""
    pick_row(sa, i)
    is_card = lambda r: f"/sabk0102/card/{sq}/" in r.url and r.request.method == "GET"
    seen = sa.locator("button:visible", has_text=re.compile(r"^\s*상세확인\s*$"))
    if pick != "3" and seen.count() == 1:   # 마감된 해는 구분 칸이 잠기고 이 버튼이 생김
        with sa.expect_response(is_card, timeout=6000) as ri:
            seen.click()
    else:
        box = sa.locator("#nm_cardgb").locator("xpath=ancestor::div[contains(@class,'LS_ngh_select2')]").locator(".fakeinput")
        if box.count() != 1:
            raise cm.Fail(f"구분 칸 {box.count()}개")
        box.click(); sa.wait_for_timeout(300)
        with sa.expect_response(is_card, timeout=6000) as ri:
            sa.keyboard.type(pick); sa.wait_for_timeout(300); sa.keyboard.press("Enter")
    now = ri.value.json()
    d = sa.locator(DLG).filter(has_text="명세서 제출 제외 대상 내역" if pick == "3" else re.compile("명세서 제출 제외 대상 내역|영수증수취"))
    d.first.wait_for(timeout=5000)
    return d.first, str((now[0] if now else {}).get("no_except") or "").strip()


def close_popup(sa):
    x = sa.locator(DLG).get_by_role("button", name=re.compile("^(취소|닫기)")).locator("visible=true")
    for _ in range(4):   # 창이 그려지는 중이면 클릭이 안 먹는다 — 다시
        if not sa.locator(DLG).count():
            break
        with contextlib.suppress(Exception):
            x.last.evaluate("b => b.click()", timeout=2000)
        sa.wait_for_timeout(500)
    if sa.locator(DLG).count():
        raise cm.Fail("창이 안 닫힘")


def key(r):
    """계정|거래처|적요 (적요 숫자는 뺌 — 달·회차만 다른 줄은 한 종류)"""
    return "|".join((str(r.get("cd_acctit")), B.key(r.get("nm_trade")), re.sub(r"\d", "", B.key(r.get("nm_remark")))))


def read_prev(ctx, main, no, name, biz, pick=None):
    cmo = B.open_sa(ctx, main, biz, name, pick)
    with lock():
        sa = cmo.__enter__()
    try:
        shut(sa)
        V.w.firm_tab = lambda c, k: (sa, False)   # set_year 가 이 탭을 쓰게
        try:
            V.set_year(ctx, Y - 1)
        except W.Stop as e:
            if "항목 0개" in str(e) or "못 읽음" in str(e):
                return {"no": no, "none": str(e)}
            raise
        try:
            slip_screen(sa)
            g = W.show_period(sa, "0101", "1231")
            rows = [r for r in g if r.get("da_date")]
            if rows and not str(rows[0]["da_date"]).startswith(str(Y - 1)):
                raise cm.Fail("조회가 전년도가 아님")
            first = {}
            for i, r in enumerate(g):
                if str(r.get("nm_cardgb")) == "3":
                    first.setdefault(key(r), i)
            codes, bad = {}, []
            sa.route("**/*", lambda r: r.continue_() if r.request.method in ("GET", "OPTIONS", "HEAD") else r.abort())   # 읽기만
            for k, i in first.items():
                try:
                    d, c = open_popup(sa, i, g[i]["sq_acttax2"], "2")
                    codes[k] = c
                    close_popup(sa)
                except Exception as e:
                    bad.append(f"{k[:40]}: {type(e).__name__} {str(e)[:80]}")
                    if len(bad) >= 5 and not codes:   # 방법 자체가 안 맞음
                        raise cm.Fail(f"코드 읽기 5번 연속 실패: {bad[-1]}")
                    close_popup(sa)
            sa.unroute("**/*")
            return {"no": no, "gl": rows, "codes": codes, "bad": bad}
        finally:
            with contextlib.suppress(Exception):
                sa.unroute("**/*")
            V.set_year(ctx, Y)   # 기수는 서버가 기억한다
    finally:
        cmo.__exit__(None, None, None)


def do_read(T, redo):
    from playwright.sync_api import sync_playwright
    os.makedirs(DATA, exist_ok=True)
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]
        main = cm.wehago_main(ctx)
        if cm.is_login(main):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        for no, name, biz in T:
            f = os.path.join(DATA, f"{no:03d}_{Y-1}.json")
            if os.path.exists(f) and not redo:
                continue
            t0 = time.time(); picks = [None]
            while picks:
                pick = picks.pop(0)
                g = f if pick is None else f.replace(f"_{Y-1}", f"-{pick+1}_{Y-1}")
                try:
                    d = read_prev(ctx, main, no, name, biz, pick)
                    json.dump(d, open(g, "w", encoding="utf-8"), ensure_ascii=False)
                    print(no, name, d.get("none") or f"전년 {len(d['gl'])}줄 · 표시 {sum(str(r.get('nm_cardgb')) == '3' for r in d['gl'])} · 코드 {len(d['codes'])}종 읽음 · 실패 {len(d['bad'])} {d['bad'][:2]}", f"({time.time()-t0:.0f}초)", flush=True)
                except B.Many as e:
                    picks = list(range(e.args[0]))
                except Exception as e:
                    print(no, name, "실패 —", type(e).__name__, str(e)[:150], flush=True)
                cm.rest(2, 3)


CODE = {15: "읍,면 지역 소재", 16: "금융,보험용역", 17: "비거주자와의 거래", 18: "농어민과의 거래", 19: "국가등과의 거래", 20: "비영리 법인과의 거래",
        21: "원천징수대상사업소득", 22: "사업의 양도", 23: "전기통신,방송용역", 24: "국외에서의 공급", 25: "공매,경매,수용", 26: "부동산 구입", 27: "주택 임대 용역",
        28: "택시 운송 용역", 29: "전산발매 통합 관리 시스템", 30: "항공기 항행 용역", 31: "간주 임대료", 32: "연체이자 지급분", 33: "송금명세서 제출분",
        34: "접대비 필요경비 부인분", 35: "유료도로 통행료"}
NOT = re.compile(r"급여|임금|상여|잡급|급료|상각|접대비|업무추진비|대손|손실|법인세|소득세등|재고|원가|기부금|수익|잡이익|매출")   # 전년도에도 표시 안 한 성격

# 여러 회사 전년도 표시에서 뚜렷한 것(2025년분 330종, 2026-12-24): (계정 글자, 거래처·적요 글자, 코드)
RULE = [(r"", r"건강보험|국민연금|고용보험|산재보험|근로복지공단|세무서|[가-힣](구|시|군)청|자동차세|주민세|재산세|등록면허세|취득세", "19"),
        (r"이자비용", r"은행|농협|수협|신협|대출|캐피탈|소상공인", "16"),
        (r"보험료", r"화재|손보|손해보험|생명|해상|보증보험", "16"),
        (r"", r"퇴직연금", "16"),
        (r"수수료|용역|외주", r"^사업소득|\|사업소득", "21")]


def rule(r):
    t = B.key(r.get("nm_trade")) + "|" + B.key(r.get("nm_remark"))
    return next((c for a, w, c in RULE if re.search(a, str(r.get("nm_acctit"))) and re.search(w, t)), "")


def won(r):
    return int(r.get("mn_bungae1") or 0)


def debit(r):
    return str(r.get("ty_gubn")) in ("1", "3") and won(r) > 30000


def learn(files):
    """전년도 자료들 → {번호: 회사 전례}, 전체 전례. 전례 = {종류: Counter(코드 또는 '' = 표시 안 함)}"""
    import collections
    firm, every = {}, collections.defaultdict(collections.Counter)
    for f in files:
        d = json.load(open(f, encoding="utf-8"))
        if "gl" not in d:
            continue
        H = collections.defaultdict(collections.Counter)
        for r in d["gl"]:
            m = str(r.get("nm_cardgb"))
            if not debit(r) or m not in ("1", "3"):
                continue
            c = d["codes"].get(key(r), "?") if m == "3" else ""
            if c == "?" or (m == "3" and not c):
                continue
            for k in kinds(r):
                H[k][c] += 1
            if c and B.key(r.get("nm_trade")):
                every[(r.get("nm_acctit"), B.key(r.get("nm_trade")))][c] += 1
        if any(c for x in H.values() for c in x):   # 전년도에 표시를 하나도 안 한 회사는 전례로 안 씀
            firm.setdefault(d["no"], []).append(H)
    return {n: sum_up(v) for n, v in firm.items()}, every


def sum_up(L):
    import collections
    H = collections.defaultdict(collections.Counter)
    for x in L:
        for k, c in x.items():
            H[k].update(c)
    return H


def kinds(r):
    """좁은 것부터: 계정·거래처·적요, 계정·거래처(거래처 없으면 뺌)"""
    a, t, m = key(r).split("|", 2)
    return ([("적요", a, t, m)] if t or m else []) + ([("거래처", a, t)] if t else [])


def pick(c):
    """전례 Counter → (코드, 갈림). 표시한 것이 90% 이상 한 코드일 때만"""
    if not c:
        return "", False
    k, n = c.most_common(1)[0]
    return (k, False) if n >= sum(c.values()) * 0.9 else ("", True)


def judge(r, H, every):
    """→ (판정, 코드, 근거). 판정 = 표시 / 확인필요 / None(대상 아님)"""
    split = False
    for k in kinds(r):
        if k in H:
            c, s = pick(H[k])
            if c and rule(r) == "19" and c != "19":
                return "확인필요", "19", f"전년도 코드 {c} — 4대보험·관공서는 보통 19"
            if c:
                return "표시", c, f"전년도 같은 {k[0]}"
            if not s:   # 전년도에 안 한 종류 — 규칙에 걸리면 사람 확인
                return ("확인필요", rule(r), "전년도에는 표시 안 함") if rule(r) and str(r.get("cd_acctit"))[:1] in "56789" and not NOT.search(str(r.get("nm_acctit"))) else (None, "", "")
            split = True
    if split and str(r.get("cd_acctit"))[:1] in "56789":
        return "확인필요", rule(r), "전년도 표시가 갈림"
    if str(r.get("cd_acctit"))[:1] not in "56789" or NOT.search(str(r.get("nm_acctit"))):
        return None, "", ""
    e = every.get((r.get("nm_acctit"), B.key(r.get("nm_trade"))))
    c, _ = pick(e)
    if c and sum(e.values()) >= 2:
        return "표시(다른 회사 전례)", c, f"다른 회사 전년도 같은 계정·거래처 {sum(e.values())}줄"
    if rule(r):
        return "표시(다른 회사 전례)", rule(r), "글자 규칙(4대보험·관공서·은행 이자·보험사·퇴직연금·사업소득)"
    return "확인필요", "", "전례 없음"


def plan(gl, H, every):
    slips = {}
    for r in gl:
        slips.setdefault((r["da_date"], r["no_acct"]), []).append(r)
    out = []
    for r in gl:
        if not debit(r) or str(r.get("nm_cardgb")) != "1" or not str(r["da_date"]).startswith(str(Y)) or str(r.get("no_exter2")) == "7":
            continue
        if str(r.get("no_exter2")) in ("88", "89"):   # 카드·현금영수증 매입에는 3 을 걸지 않음(사용자 2026-12-24) → --card
            continue
        v, c, why = judge(r, H, every)
        if not v:
            continue
        if any("카드" in str(x.get("nm_trade")) and str(x.get("ty_gubn")) in ("2", "4") for x in slips[(r["da_date"], r["no_acct"])]):
            if v != "표시":
                continue   # 카드 결제 = 적격증빙 있음
        out.append((v, c, why, r))
    return out


def build(T):
    import collections, glob, openpyxl
    from openpyxl.styles import PatternFill, Font
    firm, every = learn(glob.glob(os.path.join(DATA, f"*_{Y-1}.json")))
    wb = openpyxl.Workbook(); sm = wb.active; sm.title = "요약"; ws = wb.create_sheet("줄별")
    sm.append(["번호", "상호", "구분", "전년도 표시", "표시", "표시(다른 회사 전례)", "확인필요", "이미 표시됨(올해)", "비고"])
    ws.append(["번호", "상호", "판정", "코드", "제출제외대상 내역", "일자", "전표", "계정코드", "계정과목", "거래처", "적요", "금액", "근거", "줄번호"])
    tot = collections.Counter()
    for no, name, biz in T:
        for f in B.data_files(no):
            d = json.load(open(f, encoding="utf-8"))
            sfx = os.path.basename(f)[3:-5]
            H = firm.get(no)
            P = plan(d["gl"], H or {}, every)
            n = collections.Counter(p[0] for p in P); tot.update(n)
            was = sum(sum(v for c, v in x.items() if c) for k, x in (H or {}).items() if k[0] == "적요")
            kind = "법인" if B.corp(biz) else "성실신고" if no in SUNG else "성실신고 확인필요(매출 기준 근처, 짐작)"
            sm.append([f"{no}{sfx}", name, kind, was, n["표시"], n["표시(다른 회사 전례)"], n["확인필요"], sum(str(r.get("nm_cardgb")) == "3" for r in d["gl"] if str(r["da_date"]).startswith(str(Y))),
                       "" if H else "전년도 자료 없음(새 회사·못 읽음·해당 줄 없음)"])
            for v, c, why, r in P:
                ws.append([f"{no}{sfx}", name, v, int(c) if c else None, CODE.get(int(c), "?") if c else "", str(r["da_date"]), str(r["no_acct"]), str(r["cd_acctit"])[:3],
                           r["nm_acctit"], r["nm_trade"], r["nm_remark"], won(r), why, r["sq_acttax2"]])
    col = {"표시": "E2EFDA", "표시(다른 회사 전례)": "DDEBF7", "확인필요": "FFF2CC"}
    for row in ws.iter_rows(min_row=2):
        row[2].fill = PatternFill("solid", fgColor=col[row[2].value]); row[11].number_format = "#,##0"
    for s, W_ in ((sm, [7, 34, 22, 11, 9, 20, 10, 16, 40]), (ws, [7, 26, 20, 6, 22, 10, 7, 8, 18, 28, 34, 13, 34, 9])):
        s.freeze_panes = "A2"; s.auto_filter.ref = s.dimensions
        for c in s[1]:
            c.font = Font(bold=True)
        for i, w in enumerate(W_):
            s.column_dimensions[chr(65 + i)].width = w
    p = os.path.join(os.path.expanduser("~"), "Desktop", f"명세서제출제외_{Y}_미리보기_{datetime.date.today():%Y%m%d}.xlsx")
    wb.save(p)
    back = openpyxl.load_workbook(p, read_only=True)["줄별"]
    assert sum(1 for _ in back.iter_rows(min_row=2)) == sum(tot.values()), "저장본 줄 수 다름"
    print(p, dict(tot))


def selftest():
    r = lambda **k: {**dict(cd_acctit="82100", nm_acctit="보험료", nm_trade="건강보험", nm_remark="국민건강1월", ty_gubn=3, mn_bungae1=50000, nm_cardgb="1", da_date=int(f"{Y}0110"), no_acct="1", no_exter2="0"), **k}
    import collections
    C = collections.Counter
    a = r()
    H = {kinds(a)[0]: C({"19": 11}), kinds(a)[1]: C({"19": 11})}
    assert judge(r(nm_remark="국민건강2월"), H, {}) == ("표시", "19", "전년도 같은 적요")
    assert judge(r(nm_remark="다른글"), H, {})[:2] == ("표시", "19")
    assert judge(a, {kinds(a)[0]: C({"": 5})}, {})[:2] == ("확인필요", "19")
    u = r(nm_acctit="여비교통비", cd_acctit="81200", nm_trade="주유소", nm_remark="주유")
    assert judge(u, {kinds(u)[0]: C({"": 5})}, {})[0] is None and plan([{**u, "no_exter2": "88"}], {}, {}) == []
    assert judge(a, {kinds(a)[0]: C({"21": 5})}, {})[:2] == ("확인필요", "19")
    b = r(nm_acctit="예수금", cd_acctit="25400")
    assert judge(b, {kinds(b)[0]: C({"": 5})}, {})[0] is None
    assert rule(r(nm_acctit="이자비용", nm_trade="홍길동", nm_remark="이자")) == "" and rule(r(nm_acctit="지급수수료", nm_trade="", nm_remark="사업소득3월")) == "21"
    assert judge(a, {kinds(a)[0]: C({"": 5, "19": 5})}, {})[0] == "확인필요"
    assert judge(r(nm_acctit="직원급여", cd_acctit="80200"), {}, {})[0] is None
    assert judge(a, {}, {("보험료", "건강보험"): C({"19": 9})})[:2] == ("표시(다른 회사 전례)", "19")
    assert [p[1] for p in plan([a, r(mn_bungae1=30000), r(nm_cardgb="3")], H, {})] == ["19"]
    q = lambda u, d, m="PUT": type("Q", (), dict(url=u, post_data=d, method=m))
    ok = "no_except=19&nm_cardgb=3"
    assert put_ok(q("x/sabk0102/card/5/", ok), [5, "19"]) and not put_ok(q("x/sabk0102/card/6/", ok), [5, "19"])
    assert not put_ok(q("x/sabk0102/card/5/", ok), [5, "16"]) and not put_ok(q("x/sabk0102/card/5/", ok), [])
    from urllib.parse import urlencode
    u = lambda sq, c, v: urlencode({"sq_acttax2": sq, "update": json.dumps([{"column": c, "value": v}])})
    w = [7, {"yn_card": "1", "nm_cardgb": "4"}]
    assert card_ok(q("a/sabk0102/", u(7, "yn_card", "1")), w) and not card_ok(q("a/sabk0102/", u(8, "yn_card", "1")), w)
    assert not card_ok(q("a/sabk0102/", u(7, "yn_card", "2")), w) and not card_ok(q("a/sabk0102/", u(7, "mn_bungae1", "1")), w)
    k = r(no_exter2="88", yn_card="0")
    assert loose([k, {**k, "nm_acctit": "접대비"}, {**k, "yn_card": "1"}, {**k, "no_exter2": "90"}]) == [k]
    c = {"ty_gubn": "3", "no_exter2": "88", "da_date": Y * 10000 + 105, "cd_acctit": "81300", "yn_card": "0", "nm_cardgb": "1", "mn_bungae1": "50000"}
    L3 = [{**c, "nm_acctit": n} for n in ("접대비(기업업무추진비)", "복리후생비", "원장님")]
    assert [[r["nm_acctit"] for r in loose(L3, e)] for e in (False, True)] == [["복리후생비"], ["접대비(기업업무추진비)"]]
    print("selftest 통과")


def same(a, b):
    """표시 칸 말고 나머지가 그대로인가"""
    ks = ("da_date", "no_acct", "ty_gubn", "cd_acctit", "cd_trade", "nm_trade", "nm_remark", "mn_bungae1", "mn_bungae2")
    return all(a.get(k) == b.get(k) for k in ks)


def put_ok(req, want):
    """나가도 되는 저장 = 목표 줄·목표 코드의 카드 PUT 하나뿐 (2026-12-24 커서가 늦게 옮겨가 딴 줄에 저장된 일)"""
    from urllib.parse import parse_qs
    q = parse_qs(req.post_data or "")
    return bool(want) and req.method == "PUT" and f"/sabk0102/card/{want[0]}/" in req.url and q.get("no_except") == [want[1]] and q.get("nm_cardgb") == ["3"]


def settle(sa):
    """저장 뒤 위하고가 커서를 늦게 다음 줄로 옮긴다 — 0.9초 동안 안 움직일 때까지"""
    last, n = None, 0
    for _ in range(30):
        cur = sa.evaluate("()=>Grids.getActiveGrid().getCurrent().dataRow")
        n = n + 1 if cur == last else 0
        last = cur
        if n >= 3:
            return
        sa.wait_for_timeout(300)
    raise cm.Fail("커서가 안 멈춤")


def approved(path, no):
    """미리보기 엑셀에서 승인된 줄 {줄번호: 코드} — 판정이 정확히 '표시' 인 것만(다른 회사 전례·확인필요 제외)"""
    import openpyxl
    rows = openpyxl.load_workbook(path, read_only=True)["줄별"].iter_rows(values_only=True)
    h = next(rows); a, b, c, d = (h.index(x) for x in ("번호", "판정", "코드", "줄번호"))
    return {str(r[d]): str(r[c]) for r in rows if str(r[a]) == str(no) and r[b] == "표시"}


def do_apply(t, mx, sheet):
    import glob
    from urllib.parse import parse_qs
    from playwright.sync_api import sync_playwright
    no, name, biz = t
    ok = approved(sheet, no)
    if not ok:
        raise SystemExit("승인된 줄 없음")
    firm, every = learn(glob.glob(os.path.join(DATA, f"*_{Y-1}.json")))
    L = cm.Laps()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]
        main_ = cm.wehago_main(ctx)
        if cm.is_login(main_):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        cmo = B.open_sa(ctx, main_, biz, name)
        with lock():
            sa = cmo.__enter__()
        with contextlib.closing(type("C", (), {"close": lambda self: cmo.__exit__(None, None, None)})()):
            shut(sa); right_firm(sa, name)
            if f"{Y}.01.01" not in sa.locator("body").inner_text()[:300]:
                raise SystemExit("올해 기수가 아님 — 중단")
            slip_screen(sa)
            if re.search(r"일반전표입력\s*마감", sa.locator("body").inner_text()[:600]):
                raise SystemExit("마감된 기수 — 중단")
            end = f"{datetime.date.today():%m%d}"
            g0 = W.show_period(sa, "0101", end)
            stamp = f"{datetime.datetime.now():%Y%m%d_%H%M%S}"
            json.dump(g0, open(os.path.join(DATA, f"수정전_{no:03d}_{stamp}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            at = {r["sq_acttax2"]: i for i, r in enumerate(g0) if r.get("da_date")}
            P = [x for x in plan([r for r in g0 if r.get("da_date")], firm.get(no) or {}, every) if x[0] == "표시" and ok.get(str(x[3]["sq_acttax2"])) == x[1]]
            carded = [x for x in P if str(x[3].get("yn_card")) != "0"]   # 이미 카드 등으로 걸린 줄은 구분 칸이 없음 — 그대로 둠
            P = [x for x in P if x not in carded]
            print("이미 카드 등으로 걸려 안 넣음", len(carded), [(x[3]["da_date"], x[3]["no_acct"]) for x in carded][:10])
            had = {str(r["sq_acttax2"]) for r in g0 if r.get("da_date") and str(r.get("nm_cardgb")) == "3"}
            left = set(ok) - had - {str(x[3]["sq_acttax2"]) for x in P}
            print(f"{no} {name} 승인 {len(ok)} · 이미 3 {len(set(ok) & had)} · 그 사이 바뀌어 안 넣음 {len(left)} {sorted(left)[:20]}", flush=True)
            todo = P[:mx] if mx else P
            print(f"{no} 표시할 줄 {len(P)}, 이번에 {len(todo)}", flush=True); L.lap("읽기")
            done, want, blocked = {}, [], []

            def guard(x):
                q = x.request
                if q.method in ("GET", "OPTIONS", "HEAD") or put_ok(q, want):
                    return x.continue_()
                blocked.append((q.method, q.url.split("?")[0][-45:])); x.abort()
            sa.route("**/*", guard)
            for v, c, why, r in todo:
                sq = r["sq_acttax2"]; i = at[sq]
                cur = sa.evaluate(f"()=>Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
                if cur["sq_acttax2"] != sq or not same(cur, r):
                    raise SystemExit(f"{i}번 줄이 읽을 때와 다름 — 멈춤(저장 {len(done)}줄)")
                for _ in range(4):   # 커서가 늦게 옮겨가면 취소하고 같은 줄 다시 — 이 안에서는 저장이 안 나감(want 비어 있음)
                    settle(sa)
                    d, now = open_popup(sa, i, sq)
                    if now:
                        raise SystemExit(f"{i}번 줄에 이미 코드 {now} — 멈춤(저장 {len(done)}줄)")
                    d.locator(".fakeinput:visible, input[type=text]:visible").last.click(timeout=4000); sa.keyboard.type(c, delay=40); sa.wait_for_timeout(300)
                    on = d.locator("input[type=checkbox]").evaluate_all("e=>e.filter(x=>x.checked).map(x=>x.id)")
                    if d.locator("#gubInput").input_value() != c or on not in ([], [c]):
                        raise SystemExit(f"코드 칸이 {c} 아님(체크 {on}) — 멈춤(저장 {len(done)}줄)")
                    if sa.evaluate("()=>Grids.getActiveGrid().getCurrent().dataRow") == i:
                        break
                    close_popup(sa)
                else:
                    raise SystemExit(f"커서가 자꾸 옮겨감 — 멈춤(저장 {len(done)}줄)")
                want[:] = [sq, c]
                try:
                    with sa.expect_response(lambda x: f"/sabk0102/card/{sq}/" in x.url and x.request.method == "PUT", timeout=10000) as ri:
                        d.get_by_role("button", name=re.compile("^확인")).last.click()
                except Exception as e:
                    sa.screenshot(path=os.path.join(DATA, f"멈춤_{no:03d}.png"))
                    raise SystemExit(f"저장 응답 없음 — 멈춤(이번 저장 {len(done)}줄, {r['da_date']} {r['nm_acctit']} {r['nm_trade']} 코드 {c}): {[x.inner_text()[:200] for x in sa.locator(DLG).all()]} 막은 요청 {blocked}")
                q = parse_qs(ri.value.request.post_data or "")
                if not ri.value.ok or q.get("no_except") != [c] or q.get("nm_cardgb") != ["3"]:
                    raise SystemExit(f"저장 응답 {ri.value.status} {q.get('no_except')} — 멈춤(저장 {len(done)}줄)")
                want.clear(); done[sq] = c
                with open(os.path.join(DATA, f"저장기록_{no:03d}.csv"), "a", encoding="utf-8") as lg:
                    lg.write(f"{stamp},{sq},{r['da_date']},{c}\n")
                sa.wait_for_timeout(500)
                if sa.locator(DLG).count():
                    raise SystemExit(f"저장 뒤 창이 남음 — 멈춤(저장 {len(done)}줄)")
                if len(done) % 20 == 0:
                    print(f"  {len(done)}줄 저장", flush=True); cm.rest(2, 3)
            sa.unroute("**/*"); L.lap("저장")
            print("막은 저장 요청", blocked)
            g1 = W.show_period(sa, "0101", end)
            new = {r["sq_acttax2"]: (i, r) for i, r in enumerate(g1) if r.get("da_date")}
            old = {r["sq_acttax2"]: r for r in g0 if r.get("da_date")}
            bad = [k for k in old if k not in new or not same(old[k], new[k][1])] + [k for k in new if k not in old]
            miss = [k for k in done if str(new[k][1].get("nm_cardgb")) != "3"]
            extra = [k for k in old if k not in done and k in new and str(old[k].get("nm_cardgb")) != str(new[k][1].get("nm_cardgb"))]
            print(f"재조회: 저장 {len(done)}줄 · 3 아닌 줄 {len(miss)} · 딴 줄 표시 바뀜 {len(extra)} · 내용 바뀐 줄 {len(bad)}", flush=True)
            sa.route("**/*", lambda r: r.continue_() if r.request.method in ("GET", "OPTIONS", "HEAD") else r.abort())   # 되읽기만
            wrong = []
            with contextlib.suppress(FileNotFoundError):   # 앞서 끊긴 실행이 저장한 줄도 같이 되읽음
                for x in open(os.path.join(DATA, f"저장기록_{no:03d}.csv"), encoding="utf-8"):
                    _, k, _, c = x.strip().split(",")
                    k = next((q for q in new if str(q) == k), None)
                    if k is not None:
                        done[k] = c
            for k, c in done.items():
                _, got = open_popup(sa, new[k][0], k, "2"); close_popup(sa)
                if got != c:
                    wrong.append((k, c, got))
            print(f"코드 되읽기 {len(done)}줄 · 다름 {len(wrong)} {wrong[:3]}"); L.lap("대조")
    print(L)


CARD = {"88": "1", "89": "2"}   # 자동전표 종류 → 앞 칸(yn_card) 값. 걸면 뒤 칸은 화면에서 사라지고 값은 1 그대로(손으로 건 줄도 이 모양, 자동전송이 건 줄은 4)
ENT = re.compile(r"접대비|업무추진비")   # 2026-12-24 사용자: 접대비도 건다 → --card --ent
OWNER = re.compile(r"원장님|이사님")   # 개인사용 — 안 검


def loose(gl, ent=False):
    """관리가 풀린 카드·현금영수증 비용 줄 (ent = 접대비·업무추진비만)"""
    return [r for r in gl if debit(r) and str(r.get("no_exter2")) in CARD and str(r["da_date"]).startswith(str(Y)) and str(r.get("cd_acctit"))[:1] in "56789"
            and str(r.get("yn_card")) == "0" and str(r.get("nm_cardgb")) == "1" and bool(ENT.search(str(r.get("nm_acctit")))) == ent
            and not OWNER.search(str(r.get("nm_acctit")))]


def card_ok(req, want):
    """나가도 되는 저장 = 목표 줄의 yn_card / nm_cardgb 칸을 목표 값으로"""
    from urllib.parse import parse_qs
    q = parse_qs(req.post_data or "")
    if not want or req.method != "PUT" or not req.url.split("?")[0].endswith("/sabk0102/") or q.get("sq_acttax2") != [str(want[0])]:
        return False
    u = json.loads(q.get("update", ["[]"])[0])
    return bool(u) and all(x.get("column") in want[1] and str(x.get("value")) == want[1][x["column"]] for x in u)


def do_card(t, apply, mx, ent=False):
    from playwright.sync_api import sync_playwright
    no, name, biz = t
    L = cm.Laps()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]
        cmo = B.open_sa(ctx, cm.wehago_main(ctx), biz, name)
        with lock():
            sa = cmo.__enter__()
        try:
            shut(sa); right_firm(sa, name)
            if f"{Y}.01.01" not in sa.locator("body").inner_text()[:300]:
                raise SystemExit("올해 기수가 아님 — 중단")
            slip_screen(sa)
            end = f"{datetime.date.today():%m%d}"
            g0 = [r for r in W.show_period(sa, "0101", end)]
            old = {r["sq_acttax2"]: r for r in g0 if r.get("da_date")}
            if not old:
                raise SystemExit("일반전표가 0줄로 읽힘 — 화면이 덜 열린 것일 수 있어 중단")
            todo = loose(old.values(), ent); print(f"{no} {name} 일반전표 {len(old)}줄 · 풀린 줄 {len(todo)}", flush=True)
            for r in todo:
                print("  ", r["da_date"], r["no_acct"], r["nm_acctit"], r["nm_trade"], {"1": "카드", "2": "현금영수증"}[CARD[str(r["no_exter2"])]])
            if not apply or not todo:
                return
            todo = todo[:mx] if mx else todo
            json.dump(g0, open(os.path.join(DATA, f"카드전_{no:03d}_{datetime.datetime.now():%Y%m%d_%H%M%S}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            at = {r["sq_acttax2"]: i for i, r in enumerate(g0) if r.get("da_date")}
            want, blocked, nobox = [], [], []

            def guard(x):
                q = x.request
                if q.method in ("GET", "OPTIONS", "HEAD") or card_ok(q, want):
                    return x.continue_()
                blocked.append((q.method, q.url.split("?")[0][-40:], (q.post_data or "")[:150])); x.abort()
            sa.route("**/*", guard)
            for r in todo:
                sq, i = r["sq_acttax2"], at[r["sq_acttax2"]]
                goal = {"yn_card": CARD[str(r["no_exter2"])]}
                if sum(x["cd_acctit"] == r["cd_acctit"] for x in nobox) >= 2:   # 두 줄 연속 칸이 없던 계정 — 나머지도 같음
                    nobox.append(r); continue
                for col in goal:
                    settle(sa)
                    now = sa.evaluate(f"()=>Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
                    if now["sq_acttax2"] != sq or not same(now, r):
                        raise SystemExit(f"{i}번 줄이 읽을 때와 다름 — 멈춤")
                    if str(now[col]) == goal[col]:
                        continue
                    pick_row(sa, i)
                    box = sa.locator(f"#{col}").locator("xpath=ancestor::div[contains(@class,'LS_ngh_select2')]").locator(".fakeinput")
                    for _ in range(8):
                        if box.count():
                            break
                        sa.wait_for_timeout(300)
                    else:   # 관리항목에 카드계좌 칸이 안 나오는 계정 — 안 건드리고 넘어감
                        if not nobox:
                            sa.screenshot(path=os.path.join(DATA, f"칸없음_{no:03d}.png"))
                        nobox.append(r); continue
                    box.click(timeout=4000); sa.wait_for_timeout(300)
                    if sa.evaluate("()=>Grids.getActiveGrid().getCurrent().dataRow") != i:
                        raise SystemExit("고르기 전에 커서가 옮겨감 — 멈춤")
                    want[:] = [sq, goal]
                    try:
                        with sa.expect_response(lambda x: x.request.method == "PUT" and x.url.split("?")[0].endswith("/sabk0102/"), timeout=8000) as ri:
                            sa.keyboard.type(goal[col]); sa.wait_for_timeout(300); sa.keyboard.press("Enter")
                        if not ri.value.ok:
                            raise SystemExit(f"저장 응답 {ri.value.status} — 멈춤")
                    except SystemExit:
                        raise
                    except Exception:
                        sa.screenshot(path=os.path.join(DATA, f"카드멈춤_{no:03d}.png"))
                        raise SystemExit(f"{col} 저장 응답 없음 — 멈춤, 막은 요청 {blocked}, 창 {[d.inner_text()[:150] for d in sa.locator(DLG).all()]}")
                    sa.wait_for_timeout(600); want.clear()
            sa.unroute("**/*"); L.lap("저장")
            new = {r["sq_acttax2"]: r for r in W.show_period(sa, "0101", end) if r.get("da_date")}
            ids = {r["sq_acttax2"]: CARD[str(r["no_exter2"])] for r in todo if r not in nobox}
            miss = [k for k, v in ids.items() if str(new[k]["yn_card"]) != v]
            other = [k for k in old if k not in new or not same(old[k], new[k]) or (k not in ids and (old[k]["yn_card"], old[k]["nm_cardgb"]) != (new[k]["yn_card"], new[k]["nm_cardgb"]))]
            print(f"재조회: 건 줄 {len(ids)} · 안 걸린 줄 {len(miss)} · 딴 줄 바뀜 {len(other)} · 카드 칸 없는 줄 {len(nobox)} {sorted({x['nm_acctit'] for x in nobox})} · 막은 요청 {blocked}"); L.lap("대조"); print(L)
        finally:
            cmo.__exit__(None, None, None)


def main():
    a = argparse.ArgumentParser(); a.add_argument("--read", action="store_true"); a.add_argument("--rows"); a.add_argument("--redo", action="store_true"); a.add_argument("--apply", action="store_true"); a.add_argument("--max", type=int); a.add_argument("--card", action="store_true"); a.add_argument("--sheet", help="승인된 미리보기 엑셀"); a.add_argument("--ent", action="store_true", help="--card 와 같이: 접대비·업무추진비 줄"); a.add_argument("--selftest", action="store_true")
    o = a.parse_args()
    if o.selftest:
        return selftest()
    T = targets(B.parse_rows(o.rows) if o.rows else None)
    if o.card:
        if len(T) != 1:
            raise SystemExit("--card 는 --rows 로 회사 하나씩")
        do_card(T[0], o.apply, o.max, o.ent)
    elif o.apply:
        if len(T) != 1:
            raise SystemExit("--apply 는 --rows 로 회사 하나씩")
        if not o.sheet:
            raise SystemExit("--apply 는 --sheet 승인된 미리보기.xlsx 와 같이")
        do_apply(T[0], o.max, o.sheet)
    elif o.read:
        do_read(T, o.redo)
    else:
        build(T)


if __name__ == "__main__":
    main()
