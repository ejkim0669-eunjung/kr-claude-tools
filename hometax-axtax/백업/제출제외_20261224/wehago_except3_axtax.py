"""3만원 초과 비용 '3.명세서제출제외' + 제출제외대상 내역(코드 15~35) — 전년도 표시를 읽어 올해 일반전표에 (화면지도 섹션 72)
  (인자 없음)              미리보기 엑셀(바탕화면) — 전년도 같은 줄의 코드로 올해 줄 판정, 위하고 안 씀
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
SUNG = {3, 25, 48, 51, 53, 85}   # 성실신고확인대상 — 2024·2025귀속 종소세 폴더의 박영순·허장원 사업장
MAYBE = {69, 72}                 # 올해 매출이 성실신고 기준 근처(업태 글자 판정, 짐작) — 사람 확인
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


def open_popup(sa, i, sq, pick="3"):
    """i 줄 관리 칸 → 구분 칸 pick → 창. 돌려줌 = (창, 지금 저장된 no_except).
    이미 3인 줄은 3을 다시 골라도 창이 안 떠서, 읽을 때는 2(영수증수취 창)로 연다 — 저장을 막고 취소로 닫을 것."""
    sa.evaluate(f"()=>{{const g=Grids.getActiveGrid();g.setCurrent({{dataRow:{i},column:'gj_gubun'}})}}")
    for _ in range(8):
        sa.wait_for_timeout(400)
        xy = sa.evaluate(CELL, i)
        if xy:
            break
    else:
        raise cm.Fail(f"{i}번 줄 관리 칸 위치 없음")
    sa.locator("#sabk0102GridTop").click(position={"x": xy[0], "y": xy[1]}); sa.wait_for_timeout(700)
    if sa.evaluate("()=>Grids.getActiveGrid().getCurrent().dataRow") != i:
        raise cm.Fail(f"{i}번 줄이 안 골라짐")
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
    if x.count():
        x.last.click(timeout=3000); sa.wait_for_timeout(300)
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
        ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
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
        v, c, why = judge(r, H, every)
        if not v:
            continue
        if v != "표시" and str(r.get("no_exter2")) in ("88", "89"):   # 자동전표-카드·현금영수증 = 적격증빙 있음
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
    print("selftest 통과")


def main():
    a = argparse.ArgumentParser(); a.add_argument("--read", action="store_true"); a.add_argument("--rows"); a.add_argument("--redo", action="store_true"); a.add_argument("--selftest", action="store_true")
    o = a.parse_args()
    if o.selftest:
        return selftest()
    T = targets(B.parse_rows(o.rows) if o.rows else None)
    if o.read:
        do_read(T, o.redo)
    else:
        build(T)


if __name__ == "__main__":
    main()
