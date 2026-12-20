"""아이러브안과 수입금액표 → 위하고 매입매출전표(SABK0103) 요양·의료급여 전표 입력.

명령: "아이러브안과 수입금액 전표작성"
  python -I ilove_slip_axtax.py                  1~12월 미리보기(기본, 아무것도 안 바꿈) — 달·줄마다 할 일 판단
  python -I ilove_slip_axtax.py --apply          실제 반영 (사람이 '실제 추가' 라고 한 뒤)
  --months 11 / 11-12   달 좁히기,   --only 요양|의료|장애인   그 줄만
  --selftest            브라우저 없이 판단 규칙 점검
  --verify              바꾸지 않고 전 줄의 분개 계정까지 깊게 대조(감사용, 달마다 줄 수만큼 더 걸림)
줄마다 판단(같은 거래처+품명, 그 달 말일 줄로 찾음):
  추가 = 표에 값 있고 전표 없음 / 수정 = 금액만 다름(공급가액 칸 고침, 분개 금액은 저절로 따라옴)
  같음 = 손대지 않음 / 확인필요 = 줄이 2개 이상·말일 아님·표 빈칸인데 전표 있음·모르는 품명 → 사람에게

규칙(화면지도 섹션 22): 그 달 말일, 유형 20.면건, 금액=공급가액.
  표(의료수입금액 최종 2026, 행=6+월) 열 → 품명/거래처/분개/수입계정
  환수금은 항상 음수(2026-12-04 사람 결정). 의료급여는 자동 분개 41400 을 41500 으로 고친다.
★본인부담 중복(2026-12-19 사람 결정): 본인부담은 카드·현영(일반의료수입)에 이미 들어 있다.
  1~10월 (본인) 전표 중복분은 11/30 일반전표 29번으로 조정함 → BONIN_FROM(11월)부터 B·G열 (본인) 전표를 만들지 않고,
  그 달에 (본인) 전표가 있으면 확인필요. 1~10월 (본인) 금액이 바뀌면 조정분개도 고쳐야 하므로 '수정' 대신 확인필요.
안전: 확인필요 줄이 하나라도 있는 달은 그 달 전체를 손대지 않는다(중복·엉뚱한 수정 방지).
      바꾼 달은 다시 조회해 줄·금액·분개 계정을 대조, 틀리면 멈춤. 금액은 화면에 자릿수만 찍는다.
      로그인 화면이면 멈춤. Esc 키·F2 는 쓰지 않는다('화면구성' 창은 취소 버튼으로만 닫음).
"""
import argparse, calendar, json, os, re, sys, time
import openpyxl
from playwright.sync_api import sync_playwright

CDP = "http://127.0.0.1:9333"
YEAR = 2026
TABLE = os.path.join(os.path.expanduser("~"), "Desktop", "2026년 귀속 결산", "아이러브 안과 매출",
                     "아이러브안과 수입금액 내역 2026년귀속.xlsx")
SHEET = "의료수입금액 최종 2026"
FIRM = "아이러브안과"          # 검색어. '사용안함' 줄은 뺀다
MENU = "SABK0103"
# (표 열, 품명, 거래처 코드, 분개 1현금/2외상, 부호 '+'=표 그대로 'neg'=항상 음수, 수입계정)
LINES = [
    ("B", "요양급여(본인)", "583", "1", "+", "41400"),
    ("C", "요양급여(공단) ", "585", "2", "+", "41400"),   # 품명 끝 공백은 기존 전표와 같게
    ("E", "본인부담 환급금", "585", "2", "+", "41400"),
    ("D", "환수금", "585", "2", "neg", "41400"),
    ("G", "의료급여(본인)", "584", "1", "+", "41500"),
    ("H", "의료급여(공단)", "586", "2", "+", "41500"),
    ("I", "장애인의료비", "586", "2", "+", "41500"),        # 의료급여(공단)과 같게(2026-12-04 사람 지정)
]
TRADES = ("583", "584", "585", "586")
BONIN_COLS, BONIN_FROM = ("B", "G"), 11   # (본인) 열, 이 달부터 (본인) 전표 안 만듦(중복 방지)
ONLY = {"요양": ("B", "C", "E", "D"), "의료": ("G", "H"), "장애인": ("I",)}   # --only: 표 열로 거름
G = "Grids.getActiveGrid()"


def digits(v):
    return f"{len(str(abs(int(v))))}자리" + ("(음수)" if v < 0 else "")


def plan_month(ws, m, only=None):
    r = 6 + m
    if ws.cell(r, 1).value != m:
        raise SystemExit(f"표 {r}행 A열이 {m} 이 아님 — 표 모양이 바뀜, 멈춤")
    out = []
    for col, good, trade, bun, sign, acct in LINES:
        if only and col not in ONLY[only]:
            continue
        if col in BONIN_COLS and m >= BONIN_FROM:   # 본인부담은 카드·현영에 들어 있음 — 중복 전표 안 만듦
            continue
        v = ws[f"{col}{r}"].value
        if v in (None, "", 0):
            continue
        if not isinstance(v, (int, float)) or v != int(v):
            raise SystemExit(f"{m}월 {col}열 값이 정수가 아님 — 멈춤")
        amt = -abs(int(v)) if sign == "neg" else int(v)
        out.append(dict(col=col, good=good, trade=trade, bun=bun, acct=acct, amt=amt))
    return out


def is_login(pg):
    return pg.locator("input[type=password]").count() > 0


def cancel_cfg(sa):
    """'화면구성'(설정) 창·'품명도움' 창이 뜨면 취소 버튼으로 닫는다."""
    if sa.get_by_text("기본화면구성").filter(visible=True).count():
        b = sa.get_by_role("button", name="취소", exact=True).filter(visible=True)
        if b.count() == 1:
            b.click(); sa.wait_for_timeout(600)
    b2 = sa.get_by_role("button", name="취소(esc)").filter(visible=True)
    if b2.count() == 1:
        b2.click(); sa.wait_for_timeout(600)


def open_screen(ctx):
    """열린 SABK0103 탭(아이러브안과)이 있으면 쓰고, 없으면 위하고 메인에서 연다. (탭, 새로열었나)"""
    for x in ctx.pages:
        if MENU in x.url and "smarta" in x.url and FIRM in x.title():
            return x, False
    mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1:
        raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 1개여야 함, 멈춤")
    main = mains[0]
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(FIRM); box.press("Enter"); main.wait_for_timeout(3000)
    btns = main.locator("button.btn_quick:visible", has_text="회계")
    keep = [i for i in range(btns.count())
            if "사용안함" not in btns.nth(i).locator("xpath=ancestor::li[1] | ancestor::tr[1]").first.inner_text()]
    if len(keep) != 1:
        raise SystemExit(f"'{FIRM}' 본 회사가 {len(keep)}곳 — 1곳이어야 함, 멈춤")
    with ctx.expect_page(timeout=20000) as np:
        btns.nth(keep[0]).click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        raise SystemExit("SmartA 로그인 화면 — 멈춤")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(800)
    link = sa.locator(f"a#{MENU}")
    for i in range(1, 10):                     # 사이드바 묶음을 차례로 펼쳐 메뉴를 찾는다
        if link.filter(visible=True).count():
            break
        mb = sa.locator(f"a#menu_{i}")
        if mb.count():
            mb.first.click(); sa.wait_for_timeout(1200)
    if not link.filter(visible=True).count():
        raise SystemExit("매입매출전표입력 메뉴를 못 찾음 — 멈춤")
    link.filter(visible=True).first.click(); sa.wait_for_timeout(5000)
    cancel_cfg(sa)
    if MENU not in sa.url:
        raise SystemExit("매입매출전표입력 화면으로 못 옮김 — 멈춤")
    return sa, True


def query(sa, m):
    """기간을 그 달 1일~말일로 바꾸고 조회 → 목록 줄들."""
    last = calendar.monthrange(YEAR, m)[1]
    boxes = sa.locator(".fake_inputbox:visible").filter(
        has=sa.locator(".fakeinput", has_text=re.compile(rf"^{YEAR}\.")))
    if boxes.count() != 2:
        raise SystemExit(f"기간 칸 {boxes.count()}개 — 2개여야 함, 멈춤")
    for i, md in ((0, f"{m:02d}01"), (1, f"{m:02d}{last}")):
        boxes.nth(i).click(); sa.keyboard.type(md, delay=60); sa.keyboard.press("Tab"); sa.wait_for_timeout(400)
    shown = boxes.locator(".fakeinput").all_inner_texts()
    if shown != [f"{YEAR}.{m:02d}.01", f"{YEAR}.{m:02d}.{last}"]:
        raise SystemExit(f"기간 칸 확인 실패 {shown} — 멈춤")
    with sa.expect_response(lambda r: r.url.split("?")[0].endswith("/smarta/sabk0103/")
                            and r.request.method == "GET", timeout=30000) as rr:
        sa.locator("button:visible", has_text="조회").first.click()
    rows = json.loads(rr.value.body())["resultData"]   # 바로 읽는다(늦으면 응답이 지워짐)
    sa.wait_for_timeout(1500)
    return rows, last


def ev(sa, js):
    return sa.evaluate(js)


def text_cell(sa, s):
    """첫 키는 편집칸을 여는 데 먹힌다 → x 로 열고 전체 선택해 지운 뒤 넣고 확인 후 Enter."""
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    ev(sa, "()=>document.activeElement.select()")   # Ctrl+A 는 기존 값이 있는 칸에서 안 먹음
    sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(s); sa.wait_for_timeout(250)
    if ev(sa, "()=>document.activeElement.value").replace(",", "") != s:
        raise SystemExit("입력칸 값 확인 실패 — 멈춤")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(700)


def enter_line(sa, m, day, ln):
    cur = lambda: ev(sa, f"()=>{G}.getCurrent().column")

    def want(col):
        if cur() != col:
            raise SystemExit(f"{col} 칸이어야 하는데 {cur()} — 멈춤")
    n = ev(sa, f"()=>{G}.getDataProvider().getRowCount()") - 1
    if ev(sa, f"()=>{G}.getDataProvider().getValue({n},'nm_good')"):
        raise SystemExit("맨 아래가 빈 줄이 아님 — 멈춤")
    ev(sa, f"()=>{G}.setCurrent({{dataRow:{n},column:'mon'}})"); sa.wait_for_timeout(400)
    text_cell(sa, str(m)); want("day"); text_cell(sa, str(day)); want("ty_mth2")
    sa.keyboard.type("20", delay=150); sa.wait_for_timeout(800)   # 두 자리면 저절로 다음 칸(Enter 치면 꼬임)
    if str(ev(sa, f"()=>{G}.getDataProvider().getValue({n},'ty_mth2')")) != "20":
        raise SystemExit("유형이 20.면건이 아님 — 멈춤")
    want("nm_good"); text_cell(sa, ln["good"])
    for _ in range(3):                                            # 수량·단가 건너뜀
        if cur() == "mn_mnam":
            break
        sa.keyboard.press("Enter"); sa.wait_for_timeout(500)
    want("mn_mnam"); text_cell(sa, str(ln["amt"]))
    want("cd_trade"); text_cell(sa, ln["trade"]); sa.wait_for_timeout(800)
    if cur() == "cd_elckind":
        sa.keyboard.press("Enter"); sa.wait_for_timeout(600)
    want("ty_bungae")
    v = ev(sa, f"()=>{{const d={G}.getDataProvider();return [d.getValue({n},'mn_sum'),d.getValue({n},'cd_trade'),d.getValue({n},'nm_good')]}}")
    if v[0] != ln["amt"] or not v[1].endswith(ln["trade"]) or v[2] != ln["good"]:
        raise SystemExit("줄 값 확인 실패 — 분개(저장) 전에 멈춤")
    sa.keyboard.type(ln["bun"], delay=60); sa.wait_for_timeout(2200)   # 이때 저장되고 아래 분개 생김
    cancel_cfg(sa)
    if ln["acct"] != "41400":
        fix_acct(sa, ln)


def fix_acct(sa, ln):
    """아래 분개 그리드의 41400 줄(이 거래처)을 수입계정으로 바꾼다."""
    bb = sa.locator("#gridTop canvas").first.bounding_box()
    sa.mouse.click(bb["x"] + 120, bb["y"] + 40); sa.wait_for_timeout(700)   # 아래 그리드 첫 줄 Code 칸
    rows = ev(sa, f"()=>{{const d={G}.getDataProvider();if(d.getFieldIndex('cd_acctit')<0) return null;"
                  f"return [...Array(d.getRowCount()).keys()].map(i=>[i,d.getValue(i,'cd_acctit'),String(d.getValue(i,'cd_trade')||'').trim()])}}")
    if rows is None:
        raise SystemExit("아래 분개 그리드를 못 잡음 — 멈춤 (계정 고치기 전)")
    t = [r[0] for r in rows if r[1] == "41400" and r[2].endswith(ln["trade"])]
    if len(t) != 1:
        raise SystemExit(f"{ln['good']} 41400 분개 줄 {len(t)}개 — 멈춤")
    ev(sa, f"()=>{G}.setCurrent({{dataRow:{t[0]},column:'cd_acctit'}})"); sa.wait_for_timeout(400)
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    ev(sa, "()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(ln["acct"][:3]); sa.wait_for_timeout(300)   # 코드 치면 금액 칸으로 넘어감
    sa.keyboard.press("Enter"); sa.wait_for_timeout(1300)
    cancel_cfg(sa)


def verify(sa, m, plan):
    rows, last = query(sa, m)
    bad = 0
    for ln in plan:
        hit = [r for r in rows if r["nm_good"] == ln["good"] and (r["cd_trade"] or "").endswith(ln["trade"])
               and str(r["da_date"]) == f"{YEAR}{m:02d}{last}"]
        if len(hit) != 1:
            print(f"   ✗ {ln['good'].strip()} 줄 {len(hit)}개"); bad += 1; continue
        h = hit[0]; sq = h["sq_acttax1"]
        i = ev(sa, f"()=>{{const d={G}.getDataProvider();for(let i=0;i<d.getRowCount();i++) if(d.getValue(i,'sq_acttax1')=={sq}) return i;return -1}}")
        with sa.expect_response(lambda r: f"/smarta/sabk0103/{sq}/" in r.url, timeout=15000) as rr:
            ev(sa, f"()=>{G}.setCurrent({{dataRow:{i},column:'nm_trade'}})")
        b = json.loads(rr.value.body()); lines = b["resultData"] if isinstance(b, dict) else b
        sa.wait_for_timeout(500)
        accts = [l["cd_acctit"] for l in lines]
        cr = round(sum(float(l["mn_bungae2"] or 0) for l in lines))
        want = [ln["acct"]] if ln["bun"] == "1" else ["12000", ln["acct"]]
        ok = h["mn_sum"] == ln["amt"] and str(h["ty_mth2"]) == "20" and str(h["ty_bungae"]) == ln["bun"] \
            and accts == want and cr == ln["amt"]
        bad += not ok
        print(f"   {'통과' if ok else '✗ 다름'}  {ln['good'].strip()}  계정 {accts}")
    return bad


def row_index(sa, sq):
    return ev(sa, f"()=>{{const d={G}.getDataProvider();for(let i=0;i<d.getRowCount();i++) "
                  f"if(d.getValue(i,'sq_acttax1')=={sq}) return i;return -1}}")


def fix_amount(sa, row, ln):
    """기존 줄의 공급가액만 표 값으로. Enter 하면 바로 PUT 저장, 아래 분개 금액도 따라 바뀜."""
    i = row_index(sa, row["sq_acttax1"])
    if i < 0:
        raise SystemExit("고칠 줄을 그리드에서 못 찾음 — 멈춤")
    ev(sa, f"()=>{G}.setCurrent({{dataRow:{i},column:'mn_mnam'}})"); sa.wait_for_timeout(500)
    text_cell(sa, str(ln["amt"])); sa.wait_for_timeout(1800)
    cancel_cfg(sa)


def classify(plan, rows, m, last):
    """줄마다 (할 일, ln 또는 None, 전표 줄 또는 None, 이유)."""
    known = {(t, g) for _, g, t, *_ in LINES}
    plan_keys = {(ln["trade"], ln["good"]) for ln in plan}
    mine = [r for r in rows if (r["cd_trade"] or "").strip()[-3:] in TRADES]
    key = lambda r: ((r["cd_trade"] or "").strip()[-3:], r["nm_good"])
    acts = []
    for ln in plan:
        hit = [r for r in mine if key(r) == (ln["trade"], ln["good"])]
        if not hit:
            acts.append(("추가", ln, None, ""))
        elif len(hit) > 1:
            acts.append(("확인필요", ln, None, f"같은 줄 {len(hit)}개"))
        elif str(hit[0]["da_date"]) != f"{YEAR}{m:02d}{last}":
            acts.append(("확인필요", ln, None, "날짜가 말일 아님"))
        elif hit[0]["mn_sum"] == ln["amt"]:
            acts.append(("같음", ln, hit[0], ""))
        elif ln["col"] in BONIN_COLS and m < BONIN_FROM:
            acts.append(("확인필요", ln, hit[0], "본인부담 금액 바뀜 — 11/30 조정분개(전표29)도 같이 고쳐야 함"))
        else:
            acts.append(("수정", ln, hit[0], "금액 다름"))
    for r in mine:   # 표에 없는 전표 줄
        if key(r) in plan_keys:
            continue
        why = "표 빈칸인데 전표 있음" if key(r) in known else "모르는 품명"
        if "(본인)" in (r["nm_good"] or "") and m >= BONIN_FROM:
            why = "본인부담 전표 — 카드·현영 매출과 중복(지울지 사람 확인)"
        acts.append(("확인필요", None, r, why))
    return acts


def selftest():
    """classify 판단 점검 (브라우저 없이)."""
    ln = lambda col, good, trade, amt: dict(col=col, good=good, trade=trade, bun="2", acct="41400", amt=amt)
    row = lambda good, trade, amt, d="20260331": dict(nm_good=good, cd_trade="0000000" + trade, mn_sum=amt, da_date=d)
    plan = [ln("B", "요양급여(본인)", "583", 10), ln("C", "요양급여(공단) ", "585", 20),
            ln("E", "본인부담 환급금", "585", 5), ln("G", "의료급여(본인)", "584", 7)]
    rows = [row("요양급여(본인)", "583", 10), row("요양급여(공단) ", "585", 21),
            row("의료급여(본인)", "584", 7, "20260330"), row("환수금", "585", -3),
            row("이상한품명", "586", 1), row("카드매출", "999", 9)]
    got = [(w, (l or {}).get("col") or r["nm_good"]) for w, l, r, _ in classify(plan, rows, 3, 31)]
    want = [("같음", "B"), ("수정", "C"), ("추가", "E"), ("확인필요", "G"),
            ("확인필요", "환수금"), ("확인필요", "이상한품명")]
    assert got == want, got
    # 본인부담 중복 방지: 11월부터 (본인) 전표 있으면 확인필요, 1~10월 (본인) 금액 바뀌면 확인필요
    got = [(w, why) for w, _, _, why in classify([], [row("요양급여(본인)", "583", 10, "20261130")], 11, 30)]
    assert got == [("확인필요", "본인부담 전표 — 카드·현영 매출과 중복(지울지 사람 확인)")], got
    got = [w for w, *_ in classify([ln("B", "요양급여(본인)", "583", 11)], [row("요양급여(본인)", "583", 10)], 3, 31)]
    assert got == ["확인필요"], got
    class W:   # 표 흉내: 11월 B·G 값 있어도 계획에 안 들어감
        def cell(self, r, c): return type("C", (), {"value": 11})()
        def __getitem__(self, k): return type("C", (), {"value": 100})()
    assert [x["col"] for x in plan_month(W(), 11)] == ["C", "E", "D", "H", "I"], plan_month(W(), 11)
    assert "B" in [x["col"] for x in plan_month(type("W2", (W,), {"cell": lambda s, r, c: type("C", (), {"value": 3})()})(), 3)]
    print("selftest 통과")


def main():
    if "--selftest" in sys.argv:
        return selftest()
    ap = argparse.ArgumentParser()
    ap.add_argument("--months", default="1-12", help="예: 11 또는 11-12 (기본 1-12)")
    ap.add_argument("--apply", action="store_true", help="실제 반영 (없으면 미리보기)")
    ap.add_argument("--only", choices=list(ONLY), help="그 줄만")
    ap.add_argument("--verify", action="store_true", help="바꾸지 않고 분개 계정까지 깊게 대조")
    a = ap.parse_args()
    m1, _, m2 = a.months.partition("-")
    months = range(int(m1), int(m2 or m1) + 1)
    ws = openpyxl.load_workbook(TABLE, data_only=True)[SHEET]
    t0 = time.time()
    count = {}
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        sa, opened = open_screen(ctx)
        sa.bring_to_front()
        try:
            for k, m in enumerate(months):
                if k:
                    time.sleep(3)
                plan = plan_month(ws, m, a.only)
                rows, last = query(sa, m)
                acts = classify(plan, rows, m, last)
                if a.only:   # 다른 줄의 '표에 없는 전표' 판단은 하지 않는다
                    acts = [x for x in acts if x[1] is not None]
                todo = [x for x in acts if x[0] in ("추가", "수정")]
                stop = [x for x in acts if x[0] == "확인필요"]
                print(f"== {m}월 (표 {6 + m}행): " + ", ".join(
                    f"{w} {sum(x[0] == w for x in acts)}" for w in ("추가", "수정", "같음", "확인필요")
                    if any(x[0] == w for x in acts)) + ("표·전표 모두 없음" if not acts else ""))
                for w, ln, r, why in acts:
                    count[w] = count.get(w, 0) + 1
                    if w == "같음":
                        continue
                    name = (ln or {}).get("good") or r["nm_good"]
                    extra = f"표 {ln['col']}열 {digits(ln['amt'])}" if ln else ""
                    print(f"   {w:<4} {name.strip():<10} {extra} {why}")
                if a.verify and plan and not stop:
                    bad = verify(sa, m, plan)
                    count["깊은대조 틀림"] = count.get("깊은대조 틀림", 0) + bad
                if not a.apply or not todo:
                    continue
                if stop:
                    print("   ★확인필요 줄이 있어 이 달은 손대지 않음"); continue
                if is_login(sa):
                    raise SystemExit("로그인 화면 — 멈춤")
                for w, ln, r, _ in todo:
                    if w == "추가":
                        enter_line(sa, m, last, ln)
                    else:
                        fix_amount(sa, r, ln)
                    print(f"   {w} 함 {ln['good'].strip()}")
                bad = verify(sa, m, plan)
                print(f"   {m}월 재검사: {'전체 통과' if not bad else f'{bad}줄 확인 필요'}")
                if bad:
                    raise SystemExit("재검사 실패 — 멈춤")
        finally:
            if opened:
                sa.close()   # 스크립트가 연 SmartA 탭은 닫는다(안 닫으면 쌓임)
    print(f"{'실제 반영' if a.apply else '미리보기'} 끝, {time.time() - t0:.0f}초 — "
          + ", ".join(f"{k} {v}" for k, v in count.items()))


if __name__ == "__main__":
    main()
