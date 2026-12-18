# -*- coding: utf-8 -*-
"""아이러브안과 카드작업 — 사용자 카드 엑셀(항목·비고)대로 위하고 자동전표처리 '신용카드'(SAAC0105, 자료 4.엑셀 매입)
안 보낸 줄의 차변계정·거래처를 고치고, 전송하고, 일반전표와 대조한다. (2026-12-16 신한 896·BC 367 작업을 명령으로 정리, 화면지도 섹션 54)

python -I ilove_card_axtax.py "카드엑셀.xlsx"            미리보기(읽기만): 줄 맞춤·바꿀 칸 수·확인필요 → 바탕화면 아이러브안과_카드작업_*.xlsx
python -I ilove_card_axtax.py "카드엑셀.xlsx" --apply    고치기(일괄변경 → 한 칸씩 → 다시 읽어 대조). 전송 안 함
python -I ilove_card_axtax.py "카드엑셀.xlsx" --send     엑셀과 맞춘 '확정가능' 줄만 200줄씩 전송 → 일반전표 전후 대조
python -I ilove_card_axtax.py "카드엑셀.xlsx" --check    읽기만: 엑셀 ↔ 2026 일반전표(차변 계정·거래처) 대조
python -I ilove_card_axtax.py "카드엑셀.xlsx" --payable [--apply]  카드 결제 중 세금계산서(매입매출전표 매입)와 같은 건 → 일반전표 차변을
    미지급금(25300)·거래처=공급처 코드로(같은 회사 렌즈 카드 결제 방식, 2026-12-16 12건). 인자만=미리보기
python -I ilove_card_axtax.py --selftest
엑셀 칸은 머리글로 찾음: 일시(거래일/승인일시)·금액(금액/승인금액)·항목·비고. 신한·BC(기업) 둘 다 확인.
규칙(사용자 결정): 항목 '개인사용' → 비고 원장님/이사님(그 밖 비고=원장님) = 계정·거래처 원장님/이사님. 나머지는 MAP.
줄 맞춤 = 일자+금액(같은 값 여러 줄은 엑셀 목표가 모두 같을 때만, 다르면 가맹점 이름으로). 0원 줄('승인' 해외)은 계정이 안 들어감 → 보고만.
준비: 9333 크롬 위하고 로그인. 신용카드 탭(전체메뉴 → 자동전표처리 → 신용카드)이 없으면 연다. 위하고 Esc 키 안 씀.
"""
import argparse, collections, json, os, re, sys, time
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # python -I 는 스크립트 폴더를 안 넣음
from axtax_common import CDP, DESKTOP, WORK, wehago_main, is_login
import importlib.util

sys.stdout.reconfigure(encoding="utf-8")
_s = importlib.util.spec_from_file_location("au", os.path.join(WORK, "wehago_autoslip_send_axtax.py"))
au = importlib.util.module_from_spec(_s); _s.loader.exec_module(au)   # 칸 고치기·체크·전송 부품

FIRM, BIZ = "아이러브안과의원", "139-99-61707"   # 같은 번호로 '아이러브안과의원(급여)' 도 있음 → 줄 글로 고름
GRID = "GRID_TOP"
WHO = ("원장님", "이사님")
# 항목(공백 정리) → 차변계정 코드. 사용자 결정 2026-12-16. 잡비는 같은 이름 넷(536·640·737·848) → 판관비 848.
MAP = {"소모품비": "83000", "소포품비": "83000", "반품": "83000", "": "83000",
       "복리후생비": "81100", "복리후생비(식대)": "81100", "체력단련비": "81100",
       "교통비": "81200", "지급수수료": "83100", "지급 수수료": "83100", "자급수수료": "83100",
       "통신비": "81400", "사무용품비": "82900", "사무용품 및 비품구매": "82900", "도서인쇄비": "82600",
       "차량유지비": "82200", "자동차유지비": "82200", "의료소모품비": "85200", "의료소모품": "85200", "장비구입비": "85200",
       "수선비": "82000", "접대비": "81300", "잡비": "84800", "잡비2": "84800", "기부금": "93300"}
LENS = re.compile("렌즈|랜즈|호야")          # 렌즈 = 의료소모품비
REPAIR = re.compile(r"^수리비")              # 수리비·수리비(장비,기구,AS비용) = 소모품비
HEAD = {"dt": ("거래일", "승인일시"), "amt": ("금액", "승인금액"), "item": ("항목",), "note": ("비고",), "shop": ("가맹점명", "이용가맹점명")}
ROWS = """()=>{const g=Grids.getActiveGrid(); const r=[]; for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
  r.push({key:v.da_sbook+'-'+v.sq_sbook, da:String(v.da_sbook), st:String(v.ty_jungstat), tot:Number(v.mn_total)||0,
   cha:String(v.nm_acctit_cha||''), chacd:String(v.cd_acctit_cha||''), tr:String(v.cd_trade||''), nm:String(v.nm_trade||'').trim(),
   remark:String(v.nm_remark||'').trim()})} return r}"""
ROW4 = """k=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
  if(v.da_sbook+'-'+v.sq_sbook===k) return [String(v.nm_acctit_cha||''),String(v.cd_acctit_cha||''),String(v.nm_trade||'').trim()]}return ['','','']}"""
NAME_CODE = {"원장님": ("95200", "0000000740"), "이사님": ("95300", "0000000741")}   # 계정·거래처 코드(2026-12-16 화면)


def nz(s):
    return re.sub(r"[\s()（）㈜]|주식회사|유한회사", "", str(s or "")).lower()


def want_of(item, note):
    """→ (계정 코드 또는 이름, 거래처 이름 또는 None) / (None, '확인필요: …')"""
    it = re.sub(r"\s+", " ", str(item or "")).strip()
    if it.startswith("개인사용"):
        nt = str(note or "").strip()
        who = [w for w in WHO if nt.startswith(w)]
        w = who[0] if len(who) == 1 else "원장님"   # 비고가 물건 이름이면 원장님(사용자)
        return (w, w)
    if it == "장비구입비" or LENS.search(it):
        return ("85200", None)
    if it == "반품" or REPAIR.match(it):
        return ("83000", None)
    return (MAP[it], None) if it in MAP else (None, f"확인필요: 항목 '{it}'")


def read_xlsx(path):
    """→ [(엑셀행, YYYYMMDD, 금액, 항목, 비고, 가맹점)]"""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h or "").strip() for h in next(it)]
    col = {}
    for k, names in HEAD.items():
        hit = [i for i, h in enumerate(head) if h in names]
        if len(hit) != 1 and k != "shop":
            raise SystemExit(f"엑셀 머리글 '{'/'.join(names)}' {len(hit)}개 — 멈춤 {head}")
        col[k] = hit[0] if hit else None
    out = []
    for n, r in enumerate(it, 2):
        if not r[col["dt"]]:
            continue
        g = lambda k: r[col[k]] if col[k] is not None and col[k] < len(r) else None
        out.append((n, re.sub(r"\D", "", str(g("dt")))[:8], int(str(g("amt") or 0).replace(",", "")), g("item"), g("note"), g("shop") or ""))
    return out


def plan(rows, xl):
    """→ [(엑셀행, 화면줄|None, 계정, 거래처|None, 메모)]"""
    gk = collections.defaultdict(list)
    for r in rows:
        gk[(r["da"], r["tot"])].append(r)
    xk = collections.defaultdict(list)
    for x in xl:
        xk[(x[1], x[2])].append(x)
    out = []
    for k, xs in xk.items():
        gs = sorted(gk.get(k, []), key=lambda r: r["key"])
        ws = [want_of(x[3], x[4]) for x in xs]
        if not gs:
            out += [(x[0], None, None, None, "화면에 없음") for x in xs]; continue
        if len(gs) != len(xs) or len(set(ws)) != 1:
            # 가맹점 이름으로 짝: 목표가 다른 줄(7/6 구글·우체국), 다른 카드 줄이 같은 일자·금액으로 섞임(BC 조회 때 신한 줄, 2026-12-16)
            pair = {}
            for x in xs:
                h = [r for r in gs if nz(r["remark"]) == nz(x[5]) or nz(r["nm"]) == nz(x[5])]
                pair[x[0]] = h[0] if len(h) == 1 else None
            if None in pair.values() or len({id(v) for v in pair.values()}) != len(xs):
                out += [(x[0], None, None, None, f"확인필요: 같은 일자·금액 화면 {len(gs)}줄/엑셀 {len(xs)}줄, 가맹점으로도 못 가름") for x in xs]; continue
            gs = [pair[x[0]] for x in xs]
        for x, r, (acc, tr) in zip(xs, gs, ws):
            if acc is None:
                out.append((x[0], r, None, None, tr))
            elif r["st"] not in ("1", "5"):
                out.append((x[0], r, acc, tr, "전송됨"))
            elif k[1] == 0:
                out.append((x[0], r, acc, tr, "0원 줄(계정 안 들어감, 지울지 사람)"))
            else:
                out.append((x[0], r, acc, tr, ""))
    return out


def code_of(val, rows, col):
    """이름 → 코드(화면에 쓰인 값, 없으면 NAME_CODE). 5자리 숫자는 그대로."""
    if col == "nm_acctit_cha":
        if re.fullmatch(r"\d{5}", val):
            return val
        hit = {r["chacd"] for r in rows if re.sub(r"^\(.\)", "", r["cha"]) == val and r["chacd"] not in ("", "None")}
        return hit.pop() if len(hit) == 1 else NAME_CODE.get(val, (None,))[0]
    hit = {r["tr"] for r in rows if r["nm"] == val and r["tr"] not in ("", "None")}
    return hit.pop() if len(hit) == 1 else NAME_CODE.get(val, (None, None))[1]


def same(r, acc, tr, rows):
    a_ok = r["chacd"] == code_of(acc, rows, "nm_acctit_cha") or re.sub(r"^\(.\)", "", r["cha"]) == acc
    return a_ok, (not tr or r["nm"] == tr)


def make_todo(pl, rows):
    todo = []
    for n, r, acc, tr, m in pl:
        if r is None or acc is None or m:
            continue
        a_ok, t_ok = same(r, acc, tr, rows)
        if not a_ok:
            todo.append((r["key"], "nm_acctit_cha", acc, n))
        if not t_ok:
            todo.append((r["key"], "cd_trade", tr, n))
    return todo


def close_done(sc):
    """일괄변경 완료 창('…건 데이터가 일괄변경 되었습니다')을 기다렸다 '확인'. au.bulk_set 은 이 창을 못 기다려 묶음마다 30초 시간초과(2026-12-16)."""
    for _ in range(30):
        d = sc.locator("div:visible", has_text="일괄변경 되었습니다").filter(
            has=sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))).last
        if d.count():
            txt = d.inner_text()
            d.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(1500)
            return au.mask(txt)
        sc.wait_for_timeout(1000)
    return ""


def bulk(sc, col, code, keys):
    """au.bulk_set 순서 그대로(본보기 줄 칸 → 체크 → #AllChange → '전체일괄변경' 창 확인) + 완료 창 기다림. 안 맞는 줄 수."""
    f = au.EDIT_FIELD[col]
    model = sc.evaluate(au.FIND_VAL, [f, code])
    rest = [k for k in keys if k != model]
    if not model or not rest:
        return None
    if sc.evaluate(au.CHECK_KEYS, rest + [model]) != len(rest) + 1:
        raise au.Fail("일괄변경 체크 줄 수 다름")
    au.click_cell(sc, model, col, GRID)
    sc.locator("button#AllChange:visible").click()
    dlg = sc.locator("div:visible", has_text="전체일괄변경").filter(has=sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))).last
    dlg.wait_for(timeout=10000)
    txt = dlg.inner_text()
    m = re.search(r"([\d,]+)\s*건", txt)
    cnt = int(m.group(1).replace(",", "")) if m else -1
    if au.HEADER[col] not in txt or not (0 < cnt <= len(rest)):
        sc.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).last.click()
        raise au.Fail(f"일괄변경 창이 예상과 다름 — 취소: {au.mask(txt)}")
    dlg.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click()
    print(f"    일괄 {au.HEADER[col]} {code}: {cnt}건 → {close_done(sc)[:40]}", flush=True)
    sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
    return sum(1 for k in rest if sc.evaluate(au.ROW_VAL, [k, f]) != code)


def one_cell(sc, k, col, val):
    """한 칸. 거래처는 bank_cell(Ctrl+A·Delete)로 안 들어감 → 입력칸 열고 0.5초 뒤 글자 확인하고 Enter. 3번까지."""
    for _ in range(3):
        try:
            if col == "cd_trade":
                au.click_cell(sc, k, col, GRID)
                sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(500)
                sc.keyboard.insert_text(val); sc.wait_for_timeout(500)
                if sc.evaluate("()=>{const e=document.activeElement;return e&&e.tagName==='INPUT'?e.value:''}") != val:
                    sc.evaluate("()=>{const g=Grids.getActiveGrid(); g.cancel&&g.cancel()}"); continue
                sc.keyboard.press("Enter"); sc.wait_for_timeout(1500)
                if sc.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$")).count():
                    au.click_dialog(sc, r"^\s*취소\(esc\)\s*$")
                    sc.locator(f"#{GRID}").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
            else:
                au.bank_cell(sc, k, col, val, grid=GRID)
            for _ in range(8):   # 코드가 늦게 채워짐
                cha, chacd, nm = sc.evaluate(ROW4, k)
                if (col == "nm_acctit_cha" and (chacd == val or re.sub(r"^\(.\)", "", cha) == val)) or (col == "cd_trade" and nm == val):
                    return True
                sc.wait_for_timeout(500)
        except au.Fail as ex:   # 누른 칸이 대상 줄이 아님 등 — 쓰지 않고 다시
            print(f"    (다시) {k[:8]} {ex}", flush=True); sc.wait_for_timeout(1500)
            sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    return False


def apply(sc, xl):
    rows = sc.evaluate(ROWS)
    todo = make_todo(plan(rows, xl), rows)
    before = {r["key"]: r for r in rows}
    groups = collections.defaultdict(list)
    for k, col, val, n in todo:
        c = code_of(val, rows, col)
        if c:
            groups[(col, c)].append(k)
    for (col, c), keys in sorted(groups.items(), key=lambda g: -len(g[1])):
        if len(keys) >= 10:
            try:
                bulk(sc, col, c, keys)
            except Exception as ex:
                print(f"    일괄 못 함 {col} {c} {len(keys)}줄 — {str(ex).splitlines()[0][:80]}", flush=True)
                close_done(sc); sc.evaluate("()=>{const g=Grids.getActiveGrid(); g&&g.checkAll(false)}")
    sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    rows = sc.evaluate(ROWS)
    todo = make_todo(plan(rows, xl), rows)
    print(f"[한 칸씩] {len(todo)}칸", flush=True)
    fails = 0
    for i, (k, col, val, n) in enumerate(todo, 1):
        if one_cell(sc, k, col, val):
            fails = 0
        else:
            fails += 1
            print(f"  ★ 엑셀 {n}행 {col} '{val}' 못 넣음", flush=True)
            if fails >= 3:
                print("  연속 3칸 못 넣음 — 멈춤", flush=True); break
        if i % 25 == 0:
            print(f"    {i}/{len(todo)}", flush=True)
    sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    now = sc.evaluate(ROWS)
    pl = plan(now, xl)
    mine = {r["key"] for _, r, *_ in pl if r}
    moved = [r["key"] for r in now if r["key"] not in mine and (r["chacd"], r["nm"]) != (before[r["key"]]["chacd"], before[r["key"]]["nm"])]
    rem = [r["key"] for r in now if r["remark"] != before[r["key"]]["remark"]]
    print(f"[재대조] 엑셀대로 아닌 칸 {len(make_todo(pl, now))}, 엑셀 밖 줄 바뀜 {len(moved)}, 품명 바뀜 {len(rem)}", flush=True)
    return now, pl


def send(sc, xl):
    """엑셀과 맞춘 '확정가능' 줄만 200줄씩 전송(다른 업로드 줄 섞이지 않게)."""
    rows = sc.evaluate(ROWS)
    pl = plan(rows, xl)
    if make_todo(pl, rows):
        raise SystemExit("엑셀대로 아닌 칸이 남아 있음 — 먼저 --apply")
    ok = [r["key"] for _, r, acc, _, m in pl if r and acc and not m and r["st"] == "1"]
    print(f"[전송] 대상 {len(ok)}줄", flush=True)
    sent = 0
    while ok:
        part = ok[:au.SEND_BATCH]
        if sc.evaluate(au.CHECK_KEYS, part) != len(part):
            raise SystemExit("체크 줄 수 다름 — 멈춤")
        res = au.send_checked(sc, fix_ok=False)
        sent += len(part)
        print(f"  전송 {sent}줄 | {str(res)[:40]}", flush=True)
        time.sleep(3)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
        sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        left = {r["key"] for r in sc.evaluate(ROWS) if r["st"] == "1"}
        if set(part) & left:
            raise SystemExit(f"보낸 줄이 아직 확정가능 — 멈춤(보낸 {sent})")
        ok = [k for k in ok[len(part):] if k in left]
    return sent


def gl_rows(ctx):
    """2026 일반전표 전체 줄(읽기만) — wehago_research_salary_axtax.show_period 재사용."""
    import wehago_research_salary_axtax as W
    W.FIRM = FIRM
    tabs = [x for x in ctx.pages if "smarta.wehago.com/#/smarta/account" in x.url and "SAAC0105" not in x.url
            and FIRM in x.evaluate("()=>document.body.innerText.slice(0,300)") and "(급여)" not in x.evaluate("()=>document.body.innerText.slice(0,300)")]
    tabs.sort(key=lambda x: "SABK0102" not in x.url)
    if not tabs:
        raise SystemExit("아이러브안과의원 SmartA 탭 없음 — 멈춤")
    W.firm_tab = lambda c, k: (tabs[0], False)
    return W.show_period(W.open_slip(ctx), "0101", "1231")


def check(gl, xl):
    """엑셀 ↔ 일반전표 카드 전표(대변 현금 + 차변 한 줄). 일자+금액, 여럿이면 품명(가맹점)으로. → [(엑셀행, 결과, 전표 계정, 거래처)]"""
    slips = collections.defaultdict(list)
    for r in gl:
        slips[(str(r["da_date"]), r["no_acct"])].append(r)
    cards = collections.defaultdict(list)
    for key, ls in slips.items():
        d = [r for r in ls if str(r.get("ty_gubn")) == "3"]
        c = [r for r in ls if str(r.get("ty_gubn")) == "4" and r.get("cd_acctit") == "10100"]
        if len(d) == 1 and len(c) == 1 and d[0].get("mn_bungae1") == c[0].get("mn_bungae2"):
            cards[(key[0], int(d[0]["mn_bungae1"] or 0))].append(d[0])
    used, out = set(), []
    for n, da, amt, item, note, shop in xl:
        acc, tr = want_of(item, note)
        cand = [r for r in cards.get((da, amt), []) if id(r) not in used]
        if len(cand) > 1:
            c2 = [r for r in cand if nz(r.get("nm_remark")) == nz(shop) or nz(r.get("nm_trade")) == nz(shop)]
            cand = c2 or cand
        if not cand:
            out.append((n, "0원 줄(전표 없음)" if amt == 0 else "일반전표에 없음", "", "")); continue
        r = cand[0]; used.add(id(r))
        if r.get("cd_acctit") == "25300":   # 세금계산서로 산 것(렌즈·의료소모품)을 카드로 갚은 줄 — 업로드 안 함이 맞음(2026-12-16 신한 40줄)
            out.append((n, "미지급금 결제(카드 업로드 제외)", r.get("nm_acctit"), r.get("nm_trade"))); continue
        a_ok = r.get("cd_acctit") == acc or r.get("nm_acctit") == acc
        t_ok = not tr or r.get("nm_trade") == tr
        out.append((n, "같음" if acc and a_ok and t_ok else ("확인필요" if not acc else "다름"), r.get("nm_acctit"), r.get("nm_trade")))
    return out


def sb_rows(ctx):
    """2026 매입매출전표(SABK0103) 1~12월 목록(읽기만) — ilove_slip_axtax.query 재사용. 끝나면 일반전표 화면으로 되돌림."""
    import wehago_research_salary_axtax as W, ilove_slip_axtax as L
    W.FIRM = FIRM; L.YEAR = 2026
    gl_rows(ctx)   # SmartA 탭을 일반전표(SABK0102)로 맞춤
    sa = [x for x in ctx.pages if "SABK0102" in x.url and FIRM in x.evaluate("()=>document.body.innerText.slice(0,300)")][0]
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows = []
    for m in range(1, 13):
        r, _ = L.query(sa, m); rows += r
        sa.wait_for_timeout(2000)
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0102'); }"); sa.wait_for_timeout(6000)
    return rows


def card_lines(gl):
    """일반전표 카드 전표 차변 줄: 두 줄 전표(차변 하나 + 대변 10100 현금, 같은 금액)."""
    slips = collections.defaultdict(list)
    for r in gl:
        slips[(str(r["da_date"]), r["no_acct"])].append(r)
    out = []
    for ls in slips.values():
        d = [r for r in ls if str(r.get("ty_gubn")) == "3"]
        c = [r for r in ls if str(r.get("ty_gubn")) == "4" and r.get("cd_acctit") == "10100"]
        if len(ls) == 2 and len(d) == 1 and len(c) == 1 and d[0].get("mn_bungae1") == c[0].get("mn_bungae2"):
            out.append(d[0])
    return out


def days(a, b):
    import datetime as _d
    f = lambda s: _d.date(int(str(s)[:4]), int(str(s)[4:6]), int(str(s)[6:8]))
    return abs((f(a) - f(b)).days)


def payable_plan(gl, sb, xl):
    """엑셀 카드 줄 중 세금계산서 공급처와 이름이 같고, 금액 = 그 공급처 한 장 또는 같은 날 여러 장 합(음수 포함, 온라인팜), 45일 안 → 고칠 줄.
    → [(일반전표 차변 줄, 공급처 코드, 공급처 이름, 세금계산서 일자)]"""
    want = {(x[1], x[2]) for x in xl}
    inv = collections.defaultdict(list)          # 공급처 코드 → [(일자, 금액)]: 한 장씩 + 같은 날 합
    name = {}
    byday = collections.defaultdict(int)
    for x in sb:
        if x.get("ty_mth") != 2 or not x.get("cd_trade"):
            continue
        name[x["cd_trade"]] = x["nm_trade"]
        inv[x["cd_trade"]].append((str(x["da_date"]), int(x.get("mn_sum") or 0)))
        byday[(x["cd_trade"], str(x["da_date"]))] += int(x.get("mn_sum") or 0)
    for (cd, da), s in byday.items():
        if (da, s) not in inv[cd]:
            inv[cd].append((da, s))
    like = lambda a, b: len(a) >= 2 and len(b) >= 2 and (a in b or b in a or a[:4] == b[:4])
    used, out = set(), []
    for r in sorted(card_lines(gl), key=lambda r: str(r["da_date"])):
        amt = int(r["mn_bungae1"] or 0)
        if (str(r["da_date"]), amt) not in want or r.get("cd_acctit") in ("25300", "95200", "95300"):
            continue
        hits = []
        for cd, nm in name.items():
            if not like(nz(r.get("nm_remark") or r.get("nm_trade")), nz(nm)):
                continue
            for da, s in inv[cd]:
                if s == amt and (cd, da) not in used and days(da, r["da_date"]) <= 45:
                    hits.append((days(da, r["da_date"]), cd, da))
        if len({h[1] for h in hits}) == 1:
            h = min(hits); used.add((h[1], h[2]))
            out.append((r, h[1], name[h[1]], h[2]))
    return out


def payable_fix(ctx, fixes):
    """일반전표 그날 조회 → 차변 줄 계정 → 25300, 거래처 → 공급처 코드(W.edit, 편집칸 값이 지금 값일 때만) → 다시 읽어 확인."""
    import wehago_research_salary_axtax as W
    W.FIRM = FIRM
    sa = [x for x in ctx.pages if "SABK0102" in x.url and FIRM in x.evaluate("()=>document.body.innerText.slice(0,300)")][0]
    ok = 0
    for r, cd, nm, da in fixes:
        md = str(r["da_date"])[4:]
        rows = W.show_period(sa, md, md)
        idx = [i for i, x in enumerate(rows) if str(x.get("no_acct")) == str(r["no_acct"]) and str(x.get("ty_gubn")) == "3"
               and int(x.get("mn_bungae1") or 0) == int(r["mn_bungae1"]) and x.get("cd_acctit") == r["cd_acctit"]]
        if len(idx) != 1:
            print(f"  ★ {r['da_date']} {r['no_acct']}번 줄 {len(idx)}개 — 건너뜀", flush=True); continue
        i = idx[0]
        W.edit(sa, i, "cd_acctit", r["cd_acctit"], "25300")
        W.edit(sa, i, "cd_trade", "", cd)
        x = W.show_period(sa, md, md)[i]
        good = x.get("cd_acctit") == "25300" and str(x.get("cd_trade")) == cd
        ok += good
        print(f"  {r['da_date']} {r.get('nm_remark')} → 미지급금/{nm}: {'확인' if good else '★다름 ' + str((x.get('cd_acctit'), x.get('cd_trade')))}", flush=True)
    return ok


def open_card_tab(ctx):
    """열린 신용카드 탭(상호 확인). 없으면 SmartA(줄 글로 본 회사 확인) → 전체메뉴 '신용카드' 새 탭."""
    head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")
    t = [x for x in ctx.pages if "SAAC0105" in x.url]
    t = [x for x in t if FIRM in head(x) and "(급여)" not in head(x)]
    if len(t) == 1:
        return t[0]
    if t:
        raise SystemExit(f"아이러브안과의원 신용카드 탭 {len(t)}개 — 하나만 두세요")
    sa = [x for x in ctx.pages if "smarta.wehago.com/#/smarta/account" in x.url and FIRM in head(x) and "(급여)" not in head(x)]
    if not sa:
        m = wehago_main(ctx)
        box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
        box.fill(""); m.wait_for_timeout(300); box.fill(FIRM); box.press("Enter"); m.wait_for_timeout(4000)
        b = m.locator("button.btn_quick:visible", has_text="회계")
        rowtxt = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
        hit = [i for i in range(b.count()) if re.match(rf"\s*{FIRM}\s+{BIZ}", b.nth(i).evaluate(rowtxt))]
        if len(hit) != 1:   # au.pick_quick 은 아이러브아트센터를 고른 일 있음(2026-12-16) → 상호+번호로 직접
            raise SystemExit(f"검색 결과 '{FIRM} {BIZ}' 줄 {len(hit)}개 — 멈춤")
        with ctx.expect_page(timeout=30000) as np:
            b.nth(hit[0]).click()
        s = np.value; s.wait_for_load_state("domcontentloaded"); s.wait_for_timeout(7000)
        if is_login(s) or FIRM not in head(s) or "(급여)" in head(s):
            raise SystemExit("SmartA 가 로그인 화면이거나 다른 회사 — 멈춤")
        sa = [s]
    s = sa[0]
    if not s.locator("text=/^\\s*신용카드\\s*$/").first.is_visible():
        s.locator("button#allmenu").first.click(); s.wait_for_timeout(1000)
        s.locator("text=/전표관리 \\/ 자동전표처리/").first.click(); s.wait_for_timeout(1000)
    with ctx.expect_page(timeout=20000) as np:
        s.locator("text=/^\\s*신용카드\\s*$/").first.click()
    sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
    print("  신용카드 탭을 새로 열었음 — 조건(구분 2.매입·자료 4.엑셀·전표상태 전체)은 화면이 기억하는 값", flush=True)
    return sc


def close_pop(sc):
    """떠 있는 것 닫기: '데이터가 없습니다' 창 → 확인, 열려 있는 전표상태 고르기 → 취소. 모르는 창은 멈춤."""
    for _ in range(4):
        b = sc.locator("button:visible", has_text=re.compile(r"^\s*(확인|취소)\s*$"))
        if not b.count():
            return
        box = b.first.evaluate("e=>{let n=e;for(let i=0;i<6&&n;i++){n=n.parentElement;if(n&&n.innerText.length>15)break}return n?n.innerText:''}")
        if "데이터가 없습니다" in box:
            au.click_dialog(sc, r"^\s*확인\s*$")
        elif "전표확정" in box and "미추천" in box:
            sc.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).first.click(); sc.wait_for_timeout(800)
        else:
            raise SystemExit(f"모르는 창 — 멈춤: {au.mask(box)}")


def prepare(sc):
    """조건을 매번 맞춤(화면이 '1.매출·1.여신금융·이번 달'로 돌아가 있던 일, 2026-12-16): 자료 4.엑셀 → au.cc_prepare(구분 2.매입·시작 0101·전표상태 전체·조회)."""
    close_pop(sc)
    slot = lambda t: sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text=re.compile(f"^{t}$"))).first
    for name, want in (("구분", "2"), ("자료", "4")):
        g = slot(name).locator(".fake_inputbox").first
        if not g.inner_text().strip().startswith(want + "."):
            g.click(); sc.wait_for_timeout(400); sc.keyboard.type(want); sc.keyboard.press("Enter"); sc.wait_for_timeout(1500)
            close_pop(sc)
            if not g.inner_text().strip().startswith(want + "."):
                raise SystemExit(f"{name} 칸이 '{want}.' 로 안 바뀜({g.inner_text().strip()}) — 멈춤")
    au.cc_prepare(sc, "매입", "0101")
    if not slot("자료").locator(".fake_inputbox").first.inner_text().strip().startswith("4."):
        raise SystemExit("자료 칸이 4.엑셀 이 아님 — 멈춤")


def save(rows_out, head, tag):
    wb = openpyxl.Workbook(); w = wb.active
    w.append(head)
    for r in rows_out:
        w.append(list(r))
    dst = os.path.join(DESKTOP, f"아이러브안과_카드작업_{tag}_{time.strftime('%Y%m%d_%H%M')}.xlsx")
    wb.save(dst)
    n = sum(1 for _ in openpyxl.load_workbook(dst, read_only=True).active.iter_rows(min_row=2))
    print(f"[저장] {dst} ({n}줄{'' if n == len(rows_out) else ' ★줄 수 다름'})")


def selftest():
    assert want_of("개인사용", "원장님 (지리산)") == ("원장님", "원장님") and want_of("개인사용 ", "이사님") == ("이사님", "이사님")
    assert want_of("개인사용", "박태기나무") == ("원장님", "원장님")
    assert want_of("그외렌즈", "")[0] == "85200" and want_of("수리비(장비,기구,AS비용)", "")[0] == "83000"
    assert want_of(None, None)[0] == "83000" and want_of("잡비2", "")[0] == "84800" and want_of("모르는항목", "")[0] is None
    rows = [dict(key="a", da="20260101", st="1", tot=10, cha="(판)소모품비", chacd="83000", tr="", nm="x", remark="x"),
            dict(key="b", da="20260102", st="5", tot=20, cha="미추천", chacd="", tr="", nm="y", remark="y"),
            dict(key="c", da="20260103", st="1", tot=30, cha="", chacd="", tr="", nm="구글", remark="구글"),
            dict(key="d", da="20260103", st="1", tot=30, cha="(판)통신비", chacd="81400", tr="", nm="우체국", remark="우체국"),
            dict(key="e", da="20260104", st="5", tot=0, cha="미추천", chacd="", tr="", nm="호텔", remark="호텔")]
    xl = [(2, "20260101", 10, "소모품비 ", "", "x"), (3, "20260102", 20, "개인사용", "원장님", "y"),
          (4, "20260103", 30, "통신비", "", "우체국"), (5, "20260103", 30, "지급수수료", "", "구글"),
          (6, "20260109", 1, "잡비", "", "z"), (7, "20260104", 0, "잡비", "", "호텔")]
    got = {n: (r and r["key"], acc, tr, m) for n, r, acc, tr, m in plan(rows, xl)}
    assert got[2] == ("a", "83000", None, "") and got[3] == ("b", "원장님", "원장님", ""), got
    assert got[4][0] == "d" and got[5][0] == "c", got          # 같은 일자·금액 → 가맹점으로
    assert got[6][3] == "화면에 없음" and got[7][3].startswith("0원"), got
    todo = make_todo(plan(rows, xl), rows)
    assert ("b", "nm_acctit_cha", "원장님", 3) in todo and ("b", "cd_trade", "원장님", 3) in todo and len(todo) == 3, todo
    gl = [dict(da_date=20260101, no_acct="1", ty_gubn="3", cd_acctit="83000", nm_acctit="소모품비", mn_bungae1=10, nm_trade="x", nm_remark="x"),
          dict(da_date=20260101, no_acct="1", ty_gubn="4", cd_acctit="10100", nm_acctit="현금", mn_bungae2=10, nm_trade="신한카드"),
          dict(da_date=20260102, no_acct="2", ty_gubn="3", cd_acctit="95200", nm_acctit="원장님", mn_bungae1=20, nm_trade="원장님", nm_remark="y"),
          dict(da_date=20260102, no_acct="2", ty_gubn="4", cd_acctit="10100", nm_acctit="현금", mn_bungae2=20, nm_trade="신한카드")]
    ck = {n: res for n, res, *_ in check(gl, xl[:2] + [(8, "20260101", 10, "통신비", "", "x")])}
    assert ck == {2: "같음", 3: "같음", 8: "일반전표에 없음"}, ck   # 같은 전표를 두 번 쓰지 않음
    # 미지급금 결제: 같은 날 여러 장 합(음수 포함)·한 장, 이름 비슷, 45일 안, 한 장은 한 번만
    gl2 = [dict(da_date=20260102, no_acct="1", ty_gubn="3", cd_acctit="85200", mn_bungae1=95, nm_remark="온라인팜주식회사"),
           dict(da_date=20260102, no_acct="1", ty_gubn="4", cd_acctit="10100", mn_bungae2=95),
           dict(da_date=20260323, no_acct="2", ty_gubn="3", cd_acctit="85200", mn_bungae1=50, nm_remark="태준제약"),
           dict(da_date=20260323, no_acct="2", ty_gubn="4", cd_acctit="10100", mn_bungae2=50),
           dict(da_date=20260324, no_acct="3", ty_gubn="3", cd_acctit="85200", mn_bungae1=50, nm_remark="태준제약"),
           dict(da_date=20260324, no_acct="3", ty_gubn="4", cd_acctit="10100", mn_bungae2=50),
           dict(da_date=20260401, no_acct="4", ty_gubn="3", cd_acctit="81100", mn_bungae1=50, nm_remark="파리바게뜨"),
           dict(da_date=20260401, no_acct="4", ty_gubn="4", cd_acctit="10100", mn_bungae2=50)]
    sb = [dict(ty_mth=2, cd_trade="273", nm_trade="온라인팜 주식회사(화성)", da_date=20260131, mn_sum=100),
          dict(ty_mth=2, cd_trade="273", nm_trade="온라인팜 주식회사(화성)", da_date=20260131, mn_sum=-5),
          dict(ty_mth=2, cd_trade="448", nm_trade="(주)태준제약", da_date=20260331, mn_sum=50),
          dict(ty_mth=2, cd_trade="9", nm_trade="을지플라워", da_date=20260401, mn_sum=50)]
    xl2 = [(2, "20260102", 95, "", "", ""), (3, "20260323", 50, "", "", ""), (4, "20260324", 50, "", "", ""), (5, "20260401", 50, "", "", "")]
    got = [(str(r["da_date"]), cd) for r, cd, nm, da in payable_plan(gl2, sb, xl2)]
    assert got == [("20260102", "273"), ("20260323", "448")], got   # 태준 두 번째 카드는 세금계산서가 한 장뿐 → 안 고침, 이름 다른 꽃집은 안 봄
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--send", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--payable", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    t0 = time.time()
    xl = read_xlsx(a.xlsx)
    tag = re.sub(r"\W", "", os.path.basename(a.xlsx))[:12]
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        if a.payable:
            gl = gl_rows(ctx)
            fixes = payable_plan(gl, sb_rows(ctx), xl)
            print(f"[미지급금 결제] {len(fixes)}건 — " + ", ".join(f"{nm} {sum(1 for f in fixes if f[2] == nm)}" for nm in dict.fromkeys(f[2] for f in fixes)), flush=True)
            if a.apply and fixes:
                print(f"[고침] {payable_fix(ctx, fixes)}/{len(fixes)}건 다시 읽어 확인", flush=True)
            save([(str(r["da_date"]), r.get("nm_remark"), r.get("nm_acctit"), nm, cd, da) for r, cd, nm, da in fixes],
                 ["카드 일자", "가맹점", "고치기 전 계정", "공급처", "공급처 코드", "세금계산서 일자"], "미지급금_" + tag)
            print(f"[시간] {time.time() - t0:.0f}초"); return
        if a.check:
            res = check(gl_rows(ctx), xl)
            c = collections.Counter(r[1] for r in res)
            print(f"[대조] 엑셀 {len(xl)}줄 → " + " / ".join(f"{k} {v}" for k, v in c.most_common()))
            save(res, ["엑셀 행", "결과", "일반전표 계정", "일반전표 거래처"], "대조_" + tag)
            print(f"[시간] {time.time() - t0:.0f}초"); return
        sc = open_card_tab(ctx)
        prepare(sc)
        sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(ROWS)
        pl = plan(rows, xl)
        tally = collections.Counter((m.split(":")[0] or "대상") for *_, m in pl)
        todo = make_todo(pl, rows)
        print(f"[화면] {len(rows)}줄 / [엑셀] {len(xl)}줄 → " + " / ".join(f"{k} {v}" for k, v in tally.most_common()))
        for m, v in collections.Counter(m for *_, m in pl if m.startswith(("확인필요", "0원"))).most_common():
            print(f"  {m}: {v}줄")
        print(f"[바꿀 칸] 계정 {sum(c == 'nm_acctit_cha' for _, c, _, _ in todo)} / 거래처 {sum(c == 'cd_trade' for _, c, _, _ in todo)}", flush=True)
        if a.apply:
            rows, pl = apply(sc, xl)
        if a.send:
            sent = send(sc, xl)
            print(f"[전송] {sent}줄 — 일반전표 대조는 --check 로", flush=True)
    save([(n, r["da"] if r else "", r["nm"] if r else "", r["cha"] if r else "", acc or "", tr or "", m or "대상")
          for n, r, acc, tr, m in pl], ["엑셀 행", "일자", "거래처(화면)", "지금 계정", "바꿀 계정", "바꿀 거래처", "결과"], tag)
    print(f"[시간] {time.time() - t0:.0f}초")


if __name__ == "__main__":
    main()
