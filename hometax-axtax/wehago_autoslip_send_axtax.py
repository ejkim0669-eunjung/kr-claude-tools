# -*- coding: utf-8 -*-
"""위하고 SmartA — 자동전표처리 최종수집 일자 확인 + 미전송 확정가능분 '전표전송' (화면지도.md 섹션 23).
명령: "자동전표 전송" — 명단 = 김은정 부가세신고 거래처.xlsx (B열 법인/개인), 한미식품 제외.
기간: 법인 10월~, 개인 7월~ (사용자 지정 2026-12-04).

⚠ 전표전송은 쓰기. 지금 단계는 --survey(조회만): 항목 카드별 최종수집일·기간·건수 → 자료 있는 항목만 표시.
준비: 9333 크롬에서 위하고 로그인, 메인(wehago.com/#/main) 탭 하나.
사용:  python -I wehago_autoslip_send_axtax.py --survey            명단 전체 조회만
       python -I wehago_autoslip_send_axtax.py --survey --rows 3   명단 3번째 줄만
       python -I wehago_autoslip_send_axtax.py --selftest
결과 파일: C:\\hometax-axtax\\자동전표전송_현황_YYYYMMDD.txt (상호 들어 있음 — PC 안에만)
위하고 Esc 키는 절대 쓰지 않는다.
"""
import os, sys, re, time, random, argparse, datetime, collections
import openpyxl
from openpyxl.styles import PatternFill

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 부가세신고 거래처.xlsx"
EXCLUDE = ["한미식품", "대광건화", "주식회사치치앤코", "플레이모도"]  # 플레이모도클럽·정자점 전 작업 제외(2026-12-21)  # 대광건화: 사용자 제외 2026-12-05, 명단 87번: 기수 확인 뒤 그대로 두기(사용자 2026-12-06)
START_MONTH = {"법인": 10, "개인": 7}


class Fail(Exception):
    pass


def load_targets(rows):
    """(번호, 구분, 상호, 사업자번호) — B열 법인/개인, C열 상호, D열 사업자번호 10자리."""
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).worksheets[0]
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        name = str(r[2] or "").strip()
        kind = str(r[1] or "").strip()
        if len(biz) != 10 or kind not in START_MONTH or any(x in name.replace(" ", "") for x in EXCLUDE):
            continue
        if rows and i not in rows:
            continue
        out.append((i, kind, name, biz))
    return out


def parse_card(text):
    """카드 글씨 → (항목, 구분, 최종수집일, 기간, 건수). 자료 없으면 날짜 None."""
    t = re.sub(r"\s+", " ", text).strip()
    item = t.split(" ")[0]
    side = re.search(r"(매출|매입)\s*[\d,]+\s*건", t)  # 1,000건 넘으면 쉼표 (76번 현금영수증 매출)
    cnt = re.search(r"([\d,]+)\s*건", t)
    d = re.findall(r"\d{4}\.\d{2}\.\d{2}", t)
    return (item, side.group(1) if side else "", d[0] if d else None,
            f"{d[1]}~{d[2]}" if len(d) >= 3 else "", int(cnt.group(1).replace(",", "")) if cnt else 0)


def is_login(pg):
    return (pg.locator("input[type=password]:visible").count() > 0
            and pg.get_by_role("button", name="로그인").locator("visible=true").count() > 0)


def norm(s):
    """상호 비교용: 괄호 안 (재)(주)[본점] 등·공백·기호 제거."""
    s = re.sub(r"[（(\[［][^)）\]］]*[)）\]］]", "", str(s))
    return re.sub(r"[\s㈜\-·.,]", "", s.replace("주식회사", "")).lower()


# 같은 사업자번호 회사가 여럿일 때 고를 줄(사용자 2026-12-06): 명단번호 → (줄 글에 있어야 할 말, 없어야 할 말)
PICK_MARK = {48: ("메인", None), 68: ("대표50%", "비대표")}


def pick_quick(main, biz, name, list_no=None):
    """'회계' 버튼이 여럿이면(같은 사업자번호로 본점·지점·정리용 회사) 상호가 맞는 줄 하나만. 아니면 Fail."""
    btns = main.locator("button.btn_quick:visible", has_text="회계")
    n = btns.count()
    if n == 1:
        return btns.first
    hit = []
    for i in range(n):
        row = btns.nth(i).evaluate("e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}")
        first = re.split(r"\d{3}-\d{2}-\d{5}", row)[0]
        if norm(first) == norm(name):
            hit.append((i, "김은정" in row))
    if len(hit) > 1:  # 같은 이름이 둘 이상이면 담당자 꼬리표 '김은정' 붙은 줄만
        hit = [h for h in hit if h[1]]
    if len(hit) > 1 and list_no in PICK_MARK:
        need, avoid = PICK_MARK[list_no]
        rows_txt = {i: btns.nth(i).evaluate("e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}") for i, _ in hit}
        hit = [h for h in hit if need in rows_txt[h[0]] and not (avoid and avoid in rows_txt[h[0]])]
    hit = [h[0] for h in hit]
    if len(hit) != 1:
        raise Fail(f"검색 결과 '회계' 버튼 {n}개, 상호 맞는 줄 {len(hit)}개")
    return btns.nth(hit[0])


def open_smarta(ctx, main, biz, name, row=None):
    """wehago_collect_axtax.run_one 앞부분 복사 — 메인 검색 → '회계' → SmartA 새 탭."""
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    promo = main.locator("button.mainDialog2__close:visible")
    if promo.count():
        promo.first.click(); main.wait_for_timeout(1000)
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = pick_quick(main, biz, name, row)
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(1000)
    return sa


def survey(sa):
    cards = sa.locator("a.data_svc_card")
    sa.wait_for_timeout(2000)
    if not cards.count():  # 첫 화면에 카드가 없는 회사가 있다 — 시연대로 전체메뉴 → menu_1
        if not sa.locator("a#menu_1:visible").count():
            sa.locator("button#allmenu").first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#menu_1").first.click()
    for _ in range(10):
        if cards.count():
            break
        sa.wait_for_timeout(1000)
    if not cards.count():
        raise Fail("항목 카드 없음 (자동전표 수집 및 미처리 현황 화면이 아님)")
    return [parse_card(t) for t in cards.all_inner_texts()]


# ── 전표전송: 전자세금계산서(SAAC0103)·전자계산서(SAAC0104) ─────────────────────────
# 상태 열 ty_jungstat: 1=확정가능, 2=전표확정 (2026-12-04 명단 15번 확인). 확정가능 줄만 체크해서 보낸다.
SIMPLE = {"전자세금계산서": "saac0103/jungsang", "전자계산서": "saac0104/jungsang"}


def mask(t):
    return re.sub(r"\d", "9", re.sub(r"\s+", " ", t or "")).strip()[:80]


def click_dialog(sc, text_re, must=None, secs=8):
    """떠 있는 버튼 중 글씨가 text_re 인 것 하나를 누른다. 창 글씨(숫자 가림)를 돌려준다."""
    for _ in range(secs * 2):
        b = sc.locator("button:visible", has_text=re.compile(text_re))
        if b.count():
            break
        sc.wait_for_timeout(500)
    else:
        raise Fail(f"'{text_re}' 버튼이 안 뜸")
    if b.count() != 1:
        raise Fail(f"'{text_re}' 버튼 {b.count()}개")
    box = b.first.evaluate("e=>{let n=e;for(let i=0;i<6&&n;i++){n=n.parentElement;if(n&&n.innerText.length>15)break}return n?n.innerText:''}")
    if must and must not in box:
        raise Fail(f"예상과 다른 창: {mask(box)}")
    b.first.click(); sc.wait_for_timeout(1500)
    return mask(box)


def set_start(sc, mmdd):
    f = sc.locator("div.period_wrap .fake_inputbox:visible")
    if f.count() != 2:
        raise Fail(f"기간 칸 {f.count()}개")
    f.first.click(); sc.wait_for_timeout(400)
    sc.keyboard.type(mmdd); sc.keyboard.press("Enter"); sc.wait_for_timeout(800)
    got = sc.locator("div.period_wrap").first.inner_text()
    if f".{mmdd[:2]}.{mmdd[2:]}" not in got:
        raise Fail(f"시작일이 안 바뀜 ({mask(got)})")


def query(sc, part):
    with sc.expect_response(lambda r: part in r.url, timeout=20000):
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    sc.wait_for_timeout(1500)
    sc.locator("#GRID_TOP").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(300)  # 그리드를 active 로
    return sc.evaluate("""()=>{const g=Grids.getActiveGrid(); if(!g) return null;
        const r=[]; for(let i=0;i<g.getItemCount();i++) if(String(g.getValue(i,'ty_jungstat'))==='1') r.push(i);
        return {n:g.getItemCount(), ok:r}}""")


def send_simple(ctx, sa, item, side, mmdd, apply):
    cards = sa.locator("a.data_svc_card")
    hit = [k for k, t in enumerate(cards.all_inner_texts()) if parse_card(t)[:2] == (item, side)]
    if len(hit) != 1:
        raise Fail(f"{item}{side} 카드 {len(hit)}개")
    card = cards.nth(hit[0])
    with ctx.expect_page(timeout=20000) as np:
        card.click()
    sc = np.value
    try:
        sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        if is_login(sc):
            raise SystemExit("로그인 화면 — 중단")
        set_start(sc, mmdd)
        q = query(sc, SIMPLE[item])
        if q is None:
            raise Fail("그리드를 못 잡음")
        n = len(q["ok"])
        if not n:
            return f"{item}{side} 확정가능 0줄"
        # 한 줄씩 checkRow 하면 76번(62줄)에서 SmartA·위하고 탭이 같이 멈춤 → checkRows 한 번(2026-12-06 확인)
        sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); if(g.checkRows) g.checkRows(ids,true); else ids.forEach(i=>g.checkRow(i,true,false,true))}", q["ok"])
        chk = sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length")
        if chk != n:
            raise Fail(f"체크 {chk}줄 ≠ 확정가능 {n}줄 — 멈춤")
        if not apply:
            sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
            return f"{item}{side} 확정가능 {n}줄 (dry: 체크만 하고 풂)"
        sc.locator("button#TRANS:visible").click()
        msgs = []
        sc.wait_for_timeout(1500)
        pre = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\(Tab\)\s*$"))
        if pre.count():  # 전자계산서: 먼저 '삭제전표를 포함하여 전송' 확인창 — 그 칸이 꺼져 있을 때만 진행
            on = pre.first.evaluate("e=>{let n=e;for(let i=0;i<8&&n;i++){n=n.parentElement;if(n&&n.innerText.length>60)break}"
                                    "return [...n.querySelectorAll('input[type=checkbox]')].some(i=>i.checked)}")
            if on:
                raise Fail("'삭제전표를 포함하여 전송' 이 켜져 있음 — 멈춤")
            msgs.append(click_dialog(sc, r"^\s*확인\(Tab\)\s*$", must="삭제전표를 포함하여 전송"))
        msgs += [click_dialog(sc, r"^\s*전표전송\(Tab\)\s*$"), click_dialog(sc, r"^\s*확인\s*$")]
        left = len(query(sc, SIMPLE[item])["ok"])
        return f"{item}{side} 확정가능 {n}줄 전송 → 남은 확정가능 {left}줄 | 창: {' / '.join(msgs)}"
    finally:
        if not sc.is_closed():
            sc.close()


BANK_SANG = {"출금": "미지급금", "입금": "미수금"}  # 미추천 상대계정 기본값 (사용자 2026-12-05, 입금은 2026-12-12 외상매출금→미수금)
BANK_SANG_OK = {"출금": ("미지급금", "외상매입금"), "입금": ("미수금", "외상매출금")}  # 사용자 2026-12-12: 둘 중 전송완료 이력대로, 예외 회사 없음(한국대학봉사회·한국학생도서관 포함)
BANK_ROWS = """st=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i); if(st && String(v.ty_jungstat)!==st) continue;
    r.push({i, key:v.da_sbook+'-'+v.sq_sbook, st:String(v.ty_jungstat), code:String(v.cd_trade||'').trim(),
      sang:String(v.nm_sang_acctit||''), good2:String(v.nm_good||'').trim().slice(0,2), good:String(v.nm_good||'').trim(),
      io:Number(v.deposit_amount)>0?'입금':Number(v.withdraw_amount)>0?'출금':''})}
  return r}"""
BANK_ALL = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
    r.push({key:v.da_sbook+'-'+v.sq_sbook, d:String(v.da_sbook||''), st:String(v.ty_jungstat), t:String(v.s_date2||'').trim(),
            nm:String(v.nm_trade||'').trim(), dep:Number(v.deposit_amount)||0, wd:Number(v.withdraw_amount)||0,
            good:String(v.nm_good||'').trim(), code:String(v.cd_trade||'').trim(), sang:String(v.nm_sang_acctit||'').trim()})}
  return r}"""


def trade_hist(accts):
    """같은 회사 통장 전체에서 적요 → 거래처 코드(코드가 하나뿐인 적요만, 사용자 2026-12-12 '거래처 코드 표기해 줄 수 있는 건')."""
    m = {}
    for ra in accts:
        for r in ra:
            if r["good"] and r["code"] and r["st"] in ("1", "2"):
                m.setdefault(r["good"], set()).add(r["code"])
    return {g: next(iter(c)) for g, c in m.items() if len(c) == 1}


def sang_hist(accts):
    """전송완료(상태 2) 줄에서 거래처 코드·적요 → 입금/출금별 상대계정 횟수(BANK_SANG_OK 안의 것만)."""
    m = {}
    for ra in accts:
        for r in ra:
            io = "입금" if r.get("dep", 0) > 0 else "출금" if r.get("wd", 0) > 0 else ""
            if r["st"] == "2" and io and r.get("sang") in BANK_SANG_OK[io]:
                for k in (("c", r["code"]), ("g", r["good"])):
                    if k[1]:
                        c = m.setdefault((k, io), {}); c[r["sang"]] = c.get(r["sang"], 0) + 1
    return m


def pick_sang(io, code, good, sh):
    """같은 거래처 이력 → 같은 적요 이력 → 기본값(BANK_SANG). 이력은 많이 쓴 쪽."""
    for k in (("c", code), ("g", good)):
        c = sh.get((k, io)) if k[1] else None
        if c:
            return max(c, key=c.get)
    return BANK_SANG.get(io)


def transfer_dups(accts):
    """같은 회사 다른 통장으로 이체(사용자 2026-12-12 시연): 계좌 a 입금 = 같은 날 다른 계좌 출금 같은 금액 → 받은 쪽 입금 줄이 중복.
    보낸 쪽 출금(지급) 전표는 전송하고, 입금 줄은 확정제외. accts = 계좌별 BANK_ALL 줄 목록.
    돌려줌 = (계좌 번호별 확정제외할 입금 줄 열쇠(1 가능·4 중복·5 미추천만), 계좌 번호별 [(짝 출금 열쇠, 받은 계좌 번호)]).
    짝 출금은 1·2·5(3 제외·4 중복 출금은 짝 아님). ★거래시각(s_date2 '10-12 09:27')도 같아야 짝(2026-12-21 18번:
    날짜·금액만 보면 하이패스·카드대금 출금이 엉뚱하게 짝이 됨). 같은 날 같은 금액이 여럿이면 출금 하나에 입금 하나씩만 짝."""
    used, out, wds = set(), {}, {}
    for a, ra in enumerate(accts):
        for r in ra:
            if r["dep"] <= 0 or r["st"] not in ("1", "4", "5"):
                continue
            hit = next(((b, x["key"]) for b, rb in enumerate(accts) if b != a for x in rb
                        if x["d"] == r["d"] and x["wd"] == r["dep"] and x["st"] in ("1", "2", "5") and (b, x["key"]) not in used
                        and (not r.get("t") or not x.get("t") or r["t"] == x["t"])), None)
            if hit:
                used.add(hit); out.setdefault(a, []).append(r["key"]); wds.setdefault(hit[0], []).append((hit[1], a))
    return out, wds


def acct_codes(opts):
    """계좌 선택칸 글 '(코드)은행 이름[계좌번호]' → 계좌 번호별 금융거래처 코드(선택칸 글 그대로, 넣을 때 이대로 침). 못 읽으면 None.
    그리드 cd_trade 는 같은 숫자를 10자리로 0 채움(2026-12-21 18번 계좌 5곳 확인) → 비교는 same_code."""
    return [m.group(1) if (m := re.match(r"\s*\((\d+)\)", o)) else None for o in opts]


def same_code(a, b):
    return bool(a) and bool(b) and str(a).lstrip("0") == str(b).lstrip("0")


BANK_CHECK = """ks=>{const g=Grids.getActiveGrid(); const s=new Set(ks);
  for(const i of g.getCheckedRows()) g.checkRow(i,false,false,true);
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i); if(s.has(v.da_sbook+'-'+v.sq_sbook)) g.checkRow(i,true,false,true)}
  return g.getCheckedRows().map(i=>{const v=g.getValues(i); return v.da_sbook+'-'+v.sq_sbook})}"""
# ★checkRows·checkRow(이벤트 포함) 모두 화면이 체크로 안 봄 → '일괄변경할 전표를 체크하여 주세요'. 체크칸(canvas 왼쪽 17px)을 마우스로 눌러야 함(2026-12-12). BANK_CHECK 는 풀기용


def bank_exclude(sc, keys, apply=True):
    """이체중복 입금 줄 확정제외(사용자 2026-12-12 '직접 제외로'): 전표상태 칸(ty_jungstat, 고칠 수 있는 칸)에 3 → Enter → 저장.
    (예전 '체크 → 일괄변경 → 확정제외' 는 코드 체크를 화면이 못 알아봐 안 됐음.) 바뀐 줄 수를 돌려줌. apply=False 면 0."""
    if not apply:
        return 0
    bank_filter(sc, "전체")
    for k in keys:
        if bank_cell(sc, k, "ty_jungstat", "3") is not True:
            raise Fail("확정제외 칸 넣기 실패 — 멈춤")
    bank_filter(sc, "전체")
    now = {r["key"]: r["st"] for r in (sc.evaluate(BANK_ALL) or [])}
    return sum(1 for k in keys if now.get(k) == "3")


def bank_filter(sc, name):
    sc.locator("button.btn_filter:visible", has_text=re.compile(rf"^\s*{name}\s*[\d,]*\s*$")).first.click()
    sc.wait_for_timeout(2500)
    sc.locator("#oneTopRight").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(300)  # 그리드를 active 로


FAST_XY = """([i,col])=>{const g=Grids.getActiveGrid(); let y0=null,y1=null,x0=null,x1=null;
  for(let y=2;y<1500;y+=3){let hit=false; for(const x of [60,200,400,700]){const r=g.mouseToIndex(x,y); if(r&&r.itemIndex===i){hit=true;break}}
    if(hit){if(y0===null)y0=y; y1=y} else if(y0!==null) break}
  if(y0===null) return null; const y=(y0+y1)/2;
  for(let x=2;x<4000;x+=4){const r=g.mouseToIndex(x,y); if(r&&r.itemIndex===i&&r.fieldName===col){if(x0===null)x0=x; x1=x} else if(x0!==null) break}
  return x0===null?null:{x:(x0+x1)/2,y}}"""
# 고친 뒤 확인: 그 한 줄만 읽는다(전엔 표 전체 CC_ROWS 를 칸마다 다시 읽어 1천 줄 넘으면 느렸다)
ROW_VAL = """([k,f])=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
  if(v.da_sbook+'-'+v.sq_sbook===k) return String(v[f]==null?'':v[f]).trim()}return null}"""
EDIT_FIELD = {"ty_mth2": "ty_mth2", "nm_acctit_cha": "cd_acctit_cha", "nm_acctit_dae": "cd_acctit_dae", "cd_trade": "cd_trade", "nm_remark": "nm_remark"}


def click_cell(sc, key, col, grid):
    """key 줄의 col 칸을 마우스로 눌러 현재 칸으로. 줄이 없으면 None, 눌렀으면 True(현재 칸 확인까지)."""
    find = ("k=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);"
            "if(v.da_sbook+'-'+v.sq_sbook===k)return i}return -1}")
    for _ in range(6):  # 칸을 고친 직후엔 그리드가 다시 그려지는 중이라 잠깐 null — 기다렸다 다시
        try:
            i = sc.evaluate(find, key)
            if i < 0:
                return None
            sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setTopItem&&g.setTopItem({i}); g.setCurrent({{itemIndex:{i}, column:'{col}'}})}}")
            sc.wait_for_timeout(500)  # setCurrent 뒤 화면 밖 줄·칸으로 스크롤되는 데 시간이 걸린다
            # getCellBounds 는 스크롤된 그리드에서 화면 위치와 어긋난다(38번 현금: 10번째 줄 눌렀는데 16번째) → mouseToIndex 로 찾는다
            b = sc.evaluate(FAST_XY, [i, col])  # 빠른 길: 줄(y) 먼저, 그 줄에서 칸(x)
            if not b:
                b = sc.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); const hit=[];
                    for(let y=4;y<2000;y+=6){{ for(let x=2;x<3000;x+=8){{ const r=g.mouseToIndex(x,y);
                      if(r&&r.itemIndex==={i}&&r.fieldName==='{col}') hit.push([x,y]); }} }}
                    if(!hit.length) return null; const xs=hit.map(h=>h[0]), ys=hit.map(h=>h[1]);
                    return {{x:(Math.min(...xs)+Math.max(...xs))/2, y:(Math.min(...ys)+Math.max(...ys))/2}}}}""")
            if not b:
                raise ValueError("칸 위치 아직 없음")
            break
        except Exception:
            sc.wait_for_timeout(1000)
    else:
        raise Fail("칸 위치를 못 읽음")
    cb = sc.locator(f"#{grid} canvas").first.bounding_box()
    sc.mouse.click(cb["x"] + b["x"], cb["y"] + b["y"]); sc.wait_for_timeout(400)
    cur = sc.evaluate("()=>{const g=Grids.getActiveGrid();const c=g.getCurrent();const v=g.getValues(c.itemIndex);"
                      "return [v?v.da_sbook+'-'+v.sq_sbook:'', c.column]}")
    if cur != [key, col]:  # 다른 줄·칸에 쓰지 않도록
        raise Fail("누른 칸이 대상 줄이 아님 — 멈춤")
    return True


TY_NAME = {"3": "일반", "57": "카과", "58": "카면", "59": "카영", "61": "현과", "63": "화물"}
BULK_MIN = 10  # 같은 칸·같은 값으로 바꿀 줄이 이만큼 이상이면 화면 '일괄변경' 으로 한 번에
HEADER = {"ty_mth2": "유형", "nm_acctit_cha": "계정과목", "nm_acctit_dae": "계정과목", "cd_trade": "거래처", "nm_remark": "품명"}  # 일괄변경 창 '변경항목' 글씨(대변계정도 '계정과목', 76번 확인)
FIND_VAL = """([f,v])=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const x=g.getValues(i);
  if(String(x[f]==null?'':x[f]).trim()===v) return x.da_sbook+'-'+x.sq_sbook}return null}"""
CHECK_KEYS = """ks=>{const g=Grids.getActiveGrid();const s=new Set(ks);g.checkAll(false);
  const idx=[]; for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i); if(s.has(v.da_sbook+'-'+v.sq_sbook)) idx.push(i)}
  if(g.checkRows) g.checkRows(idx,true); else idx.forEach(i=>g.checkRow(i,true,false,true));  // 한 줄씩 체크하면 1천 줄 넘을 때 탭이 죽음(76번)
  return g.getCheckedRows().length}"""


def name_to_good(sc, keys, names):
    """사용자 시연(2026-12-06): 줄 체크 → '일괄변경기능' → '거래처명을품명으로일괄변경' → 창 '확인' = 체크한 줄 품명을 그 줄 거래처명으로.
    매입 품명을 한 칸씩(칸마다 3~5초) 넣지 않으려고. 다시 읽어 안 맞은 줄 키 목록을 돌려준다(그 줄은 한 칸씩으로)."""
    if sc.evaluate(CHECK_KEYS, keys) != len(keys):
        return list(keys)
    b = sc.locator("button", has_text=re.compile(r"^\s*일괄변경기능\s*$")).filter(visible=True)
    if b.count() != 1:
        sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
        return list(keys)
    b.first.click(timeout=8000); sc.wait_for_timeout(1200)  # 좌표 클릭은 버튼 끝을 눌러 안 열림 → locator.click
    m = sc.locator("span:visible", has_text=re.compile(r"^\s*거래처명을품명으로일괄변경\s*$"))
    if m.count() != 1:
        b.first.click(); sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
        return list(keys)
    m.first.click(timeout=8000); sc.wait_for_timeout(1500)
    click_dialog(sc, r"^\s*확인\s*$", must="품명으로 일괄")
    sc.wait_for_timeout(2500)
    done = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))
    if done.count() == 1:  # 완료 안내 창
        click_dialog(sc, r"^\s*확인\s*$")
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
    left = [k for k in keys if (sc.evaluate(ROW_VAL, [k, "nm_remark"]) or "").strip() != names[k]]
    print(f"    품명 일괄(거래처명→품명): {len(keys)}줄 중 안 맞는 줄 {len(left)}", flush=True)
    return left


class BulkSkip(Exception):
    """일괄변경 창이 안 떠서 이 묶음은 한 칸씩 넣는다(args[0] = 줄 키)."""


def bulk_set(sc, col, val, keys):
    """사용자 시연(2026-12-05): 값이 맞는 줄의 그 칸을 누르고 '일괄변경' → '전체일괄변경' 창(변경항목·변경내용·건수) '확인'
    = 체크한 줄 중 값이 다른 줄 전부에 그 칸 값을 넣는다. 맞는 줄이 없으면 한 줄을 먼저 고쳐 본보기로. 안 맞는 줄 수를 돌려준다."""
    f = EDIT_FIELD[col]
    rest = list(keys)
    model = sc.evaluate(FIND_VAL, [f, str(val)])
    if not model:
        bank_cell(sc, rest[0], col, val, grid="GRID_TOP")
        if sc.evaluate(ROW_VAL, [rest[0], f]) != str(val):
            raise Fail(f"본보기 줄 {HEADER[col]} 넣기 실패")
        model = rest.pop(0)
        if not rest:
            return 0
    n = sc.evaluate(CHECK_KEYS, rest + [model])
    if n != len(rest) + 1:
        raise Fail(f"일괄변경 체크 {n}줄 ≠ {len(rest) + 1}줄")
    if click_cell(sc, model, col, "GRID_TOP") is None:
        raise Fail("본보기 줄을 못 찾음")
    sc.locator("button#AllChange:visible").click()
    dlg = sc.locator("div:visible", has_text="전체일괄변경").filter(
        has=sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))).last
    for _try in range(2):
        try:
            dlg.wait_for(timeout=10000)
            break
        except Exception:
            pass
        sc.screenshot(path=os.path.join(os.environ.get("TEMP", r"C:\hometax-axtax"), "bulk_nodialog.png"))
        box = sc.evaluate(r"""()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/^\s*(확인|취소)\s*$/.test(b.innerText))
            .map(x=>{let n=x;for(let i=0;i<6&&n;i++){n=n.parentElement;if(n&&n.innerText.length>15)break}return n?n.innerText:''})""")
        box = box[0] if box else ""
        if _try == 0 and "인 데이터를 제외하고 일괄변경" in box:  # 18번: 본보기가 전표확정 줄이면 먼저 이 창 → 확인(확정 줄은 위하고가 뺌) → 원래 창
            click_dialog(sc, r"^\s*확인\s*$", must="제외하고 일괄변경")
            continue
        if box:
            c = sc.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$"))
            if c.count() != 1:
                raise Fail(f"일괄변경 뒤 알 수 없는 창 — 멈춤: {mask(box)}")
            c.first.click(); sc.wait_for_timeout(800)
        print(f"    일괄변경 창 안 뜸({HEADER[col]}) → 한 칸씩: {mask(box) or '안내 없음'}", flush=True)
        sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
        raise BulkSkip(rest + [model])
    txt = dlg.inner_text()
    m = re.search(r"([\d,]+)\s*건", txt)
    cnt = int(m.group(1).replace(",", "")) if m else -1
    disp = sc.evaluate(ROW_VAL, [model, col])  # 본보기 줄 화면 글씨(계정 이름·품명) = 창 '변경내용'
    same = bool(disp) and disp in txt
    if col == "ty_mth2":  # 창은 유형을 이름으로 보여 줌(카과 등, 15번 2026-12-12) — 화면 안내 '3.일반 57.카과 58.카면 59.카영 63.화물'
        same = TY_NAME.get(str(val), "?") in txt
    if col == "cd_trade":  # 창은 거래처 코드를 앞 0 을 줄여 보여 줌(71번: 5자리) → 숫자로 비교
        mc = re.search(r"거래처\s+(\d+)\s+[\d,]+\s*건", txt)
        same = bool(mc) and str(val).strip().isdigit() and int(mc.group(1)) == int(str(val).strip())
    if HEADER[col] not in txt or not same or not (0 < cnt <= len(rest)):
        sc.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).last.click()
        raise Fail(f"일괄변경 창이 예상과 다름({HEADER[col]}, {cnt}건 / 대상 {len(rest)}줄) — 취소 [{mask(txt).replace(chr(10), ' / ')[:200]}]")
    dlg.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click()
    for _ in range(20):  # 끝나면 그리드가 다시 그려짐. 완료 안내 창이 뜨면 읽고 닫는다
        sc.wait_for_timeout(1000)
        done = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))
        fin = sc.locator("div:visible", has_text="일괄변경 되었습니다").filter(has=done).last  # 카드 화면 완료 창(2026-12-12)
        if fin.count():
            print("    일괄변경 뒤 창:", mask(fin.inner_text())[:60].replace(chr(10), " "), flush=True)
            fin.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(1500)
            break
        if done.count() == 1 and not sc.locator("div:visible", has_text="전체일괄변경").count():
            print("    일괄변경 뒤 창:", click_dialog(sc, r"^\s*확인\s*$")[:60], flush=True)
            break
        if not done.count():
            break
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    left = sum(1 for k in rest if sc.evaluate(ROW_VAL, [k, f]) != str(val))
    print(f"    일괄변경 {HEADER[col]}: 창 {cnt}건, 안 맞는 줄 {left}", flush=True)
    return left


def bank_cell(sc, key, col, text, grid="oneTopRight"):
    """key 줄의 col 칸에 text 를 넣고 Enter. 코드도움·등록 창이 뜨면 '취소(esc)' 버튼으로 닫고 False(Esc 키 금지)."""
    """줄이 필터에서 빠졌으면(가능으로 바뀜) None."""
    if click_cell(sc, key, col, grid) is None:
        return None
    sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(300)
    sc.keyboard.press("Control+a"); sc.keyboard.press("Delete")
    if text.isascii():
        sc.keyboard.type(text, delay=80)  # 숫자는 키 입력으로 (유형 칸은 insert_text 로는 안 바뀜)
    else:
        sc.keyboard.insert_text(text)  # 한글은 type 로 넣으면 첫 글자만 들어감
    sc.wait_for_timeout(300)
    try:  # 저장 PUT 이 오면 바로 다음으로(전엔 무조건 2초). 코드도움 창이 뜨면 PUT 이 늦거나 없음 → 4초 뒤 창 확인
        with sc.expect_response(lambda r: r.request.method == "PUT" and "/smarta/saac010" in r.url, timeout=4000):
            sc.keyboard.press("Enter")
        sc.wait_for_timeout(300)
    except Exception:
        pass
    if sc.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$")).count():
        click_dialog(sc, r"^\s*취소\(esc\)\s*$")
        # 창을 닫으면 active 그리드가 바뀐다(칸 위치 null) → 다시 눌러 잡고, 입력하던 글자는 되돌림
        sc.locator(f"#{grid}").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
        sc.evaluate("()=>{const g=Grids.getActiveGrid(); g.cancel&&g.cancel()}"); sc.wait_for_timeout(300)
        return False
    return True


def send_bank(ctx, sa, mmdd, apply):
    """통장: 계좌마다 ① 미추천 줄 — 코드 없으면 같은 적요 이력 코드 → 없으면 적요 앞 두 글자로 거래처, 상대계정 출금=미지급금·입금=미수금
    ② 가능 줄 전부 체크 → #TRANSDATA → 확인 → 전표전송(Tab) → 확인. dry 는 ①② 모두 세기만."""
    cards = sa.locator("a.data_svc_card")
    hit = [k for k, t in enumerate(cards.all_inner_texts()) if parse_card(t)[0] == "통장"]
    if len(hit) != 1:
        raise Fail(f"통장 카드 {len(hit)}개")
    with ctx.expect_page(timeout=20000) as np:
        cards.nth(hit[0]).click()
    sc = np.value
    out = []
    try:
        sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        if is_login(sc):
            raise SystemExit("로그인 화면 — 중단")
        bad = sc.locator(".WSC_LUXDraggableDialog:visible").filter(has_text="통장 이상 데이터 확인")
        if bad.count():  # 69번(2026-12-06): 지난해 이상 내역 안내 창. 사용자 '2025년분은 건드리지마' → '삭제' 말고 '확인'만(창만 닫힘, 다시 열면 그대로 뜸 확인)
            if str(datetime.date.today().year) in bad.first.inner_text():
                raise Fail("'통장 이상 데이터 확인' 창에 올해 자료가 있음 — 멈춤, 사람 확인")
            bad.first.locator("button", has_text=re.compile(r"^\s*확인\s*$")).click(); sc.wait_for_timeout(1500)
            if bad.count():
                raise Fail("'통장 이상 데이터 확인' 창이 안 닫힘 — 멈춤")
        set_start(sc, mmdd)
        sel = sc.locator("select:visible")
        if sel.count() != 1:
            raise Fail(f"계좌 선택칸 {sel.count()}개")
        # 이체 중복: 계좌 전체를 먼저 읽어 같은 날 다른 계좌 입금과 짝인 출금 줄을 찾는다(사용자 2026-12-12)
        with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
        sc.wait_for_timeout(2000)
        allrows = []
        for k in range(sel.first.locator("option").count()):
            if k:
                with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                    sel.first.select_option(index=k)
                sc.wait_for_timeout(2000)
            bank_filter(sc, "전체")
            allrows.append(sc.evaluate(BANK_ALL) or [])
        opts = sel.first.evaluate("s=>[...s.options].map(o=>o.text)")
        if len(allrows) > 1:  # 본 순서가 계좌1부터 '조회'로 시작하도록 되돌림
            sel.first.select_option(index=0); sc.wait_for_timeout(2000)
        dups, wpairs = transfer_dups(allrows)
        codes = acct_codes(opts)
        curs = [{r["key"]: r for r in ra} for ra in allrows]
        hist = trade_hist(allrows)
        shist = sang_hist(allrows)
        oi, n_acc = 0, 1
        while oi < n_acc:
            with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                if oi:
                    sel.first.select_option(index=oi)
                else:
                    sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
            sc.wait_for_timeout(2000)
            if not oi:  # 조회 뒤 계좌 목록이 그 기간에 자료 있는 계좌만으로 줄어든다(6번: 20→6)
                n_acc = sel.first.locator("option").count()
            if sel.first.evaluate("s=>s.selectedIndex") != oi:
                raise Fail(f"계좌{oi + 1} 선택이 안 됨")
            if f".{mmdd[:2]}.{mmdd[2:]}" not in sc.locator("div.period_wrap").first.inner_text():
                raise Fail(f"계좌{oi + 1} 시작일이 풀림")
            # ① 미추천
            bank_filter(sc, "미추천")
            dup = set(dups.get(oi, []))
            exmsg = ""
            if dup:
                if apply:
                    try:  # 전표상태 칸에 3(2026-12-12) — 안 되면 그 줄만 안 보내고 표시
                        n_ex = bank_exclude(sc, sorted(dup))
                        exmsg = f" / 이체중복 입금 {len(dup)}줄 → 확정제외 {n_ex}줄"
                    except Fail as e:
                        exmsg = f" / 이체중복 입금 {len(dup)}줄 확정제외 실패({e})"
                        sc.evaluate(BANK_CHECK, [])
                else:
                    exmsg = f" / 이체중복 입금 {len(dup)}줄 (dry: 확정제외 대상)"
            # 이체 보낸 쪽 출금: 거래처 = 받은 계좌 금융거래처 코드, 상대계정 = 보통예금(사용자 2026-12-21, 18번 확정 전표 꼴)
            cur = curs[oi] if oi < len(curs) else {}
            tw = {k: b for k, b in wpairs.get(oi, []) if cur.get(k, {}).get("st") in ("1", "5")}
            twfix = 0
            hold = {k for k, b in tw.items() if not codes[b]}  # 못 고친 이체 출금은 안 보냄(미지급금으로 나가지 않게)
            need = {k: b for k, b in tw.items() if codes[b] and not (same_code(cur[k]["code"], codes[b]) and cur[k]["sang"] == "보통예금")}
            if need and apply:
                bank_filter(sc, "전체")
                for k, b in need.items():
                    ok1 = same_code(cur[k]["code"], codes[b]) or bank_cell(sc, k, "cd_trade", codes[b]) is True
                    ok2 = ok1 and (cur[k]["sang"] == "보통예금" or bank_cell(sc, k, "nm_sang_acctit", "보통예금") is True)
                    now = (sc.evaluate(ROW_VAL, [k, "cd_trade"]), sc.evaluate(ROW_VAL, [k, "nm_sang_acctit"]))
                    if ok2 and same_code(now[0], codes[b]) and now[1] == "보통예금":
                        twfix += 1
                    else:
                        hold.add(k)
                bank_filter(sc, "미추천")
            elif need:
                hold |= set(need)  # dry: 아직 안 고쳤으니 보낼 줄로 세지 않음
            twbad = len(hold) if apply else len([k for k in tw if not codes[tw[k]]])
            if tw:
                exmsg += (f" / 이체 출금 {len(tw)}줄(고칠 {len(need)}" + (f", 고침 {twfix}" if apply else ", dry") +
                          (f", 받은계좌 코드 못찾음·실패 {twbad}" if twbad else "") + ")")
            mi = [r for r in (sc.evaluate(BANK_ROWS, "5") or []) if r["key"] not in dup and r["key"] not in tw]
            fixed = nocode = bad = gone = 0
            if apply:
                for r in mi:
                    if not r["code"] and (r["good"] in hist or r["good2"]):
                        got = bank_cell(sc, r["key"], "cd_trade", hist.get(r["good"], r["good2"]))
                        if got is None:
                            gone += 1; continue
                        if not got:
                            nocode += 1
                    code = sc.evaluate(ROW_VAL, [r["key"], "cd_trade"]) or r["code"]
                    want = pick_sang(r["io"], code, r["good"], shist) if r["io"] else None
                    if not want:
                        bad += 1; continue
                    if bank_cell(sc, r["key"], "nm_sang_acctit", want) is None:
                        gone += 1; continue
                    now = sc.evaluate("k=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);"
                                      "if(v.da_sbook+'-'+v.sq_sbook===k)return String(v.nm_sang_acctit)}return ''}", r["key"])
                    if now == want:
                        fixed += 1
                    else:
                        bad += 1
            else:
                nocode = sum(1 for r in mi if not r["code"])
                byhist = sum(1 for r in mi if not r["code"] and r["good"] in hist)
            io = {d: sum(1 for r in mi if r["io"] == d) for d in ("입금", "출금")}
            msg = f"계좌{oi + 1} 미추천 {len(mi)}줄(입금{io['입금']}·출금{io['출금']}, " + (
                f"상대계정 넣음 {fixed}, 거래처 못찾음 {nocode}, 목록에서 빠짐 {gone}, 실패 {bad})" if apply else f"코드없음 {nocode}, 이력코드 {byhist})")
            msg += exmsg
            # ② 중복(4): 전송하지 않고 확정제외(3)로 표기(사용자 2026-12-21 '중복분은 제외로', 12-12 '중복도 전송'을 바꿈)
            bank_filter(sc, "중복")
            dk = [r["key"] for r in (sc.evaluate(BANK_ROWS, "4") or []) if r["key"] not in dup]
            if dk:
                if apply:
                    try:
                        msg += f" / 중복 {len(dk)}줄 → 확정제외 {bank_exclude(sc, dk)}줄"
                    except Fail as e:
                        msg += f" / 중복 {len(dk)}줄 확정제외 실패({e})"
                else:
                    msg += f" / 중복 {len(dk)}줄 (dry: 확정제외 대상)"
            # ③ 가능 전송 (못 고친 이체 출금은 빼고)
            msg += send_bank_tab(sc, oi, "가능", "1", dup | hold, apply)
            out.append(msg)
            oi += 1
        return "통장 " + " ; ".join(out)
    finally:
        if not sc.is_closed():
            sc.close()


def send_bank_tab(sc, oi, fname, st, dup, apply):
    """필터 fname 의 상태 st 줄(이체중복 입금 빼고) 전부 체크 → #TRANSDATA → 확인. 메시지 조각을 돌려줌."""
    msg = ""
    bank_filter(sc, fname)
    ok = [r["i"] for r in (sc.evaluate(BANK_ROWS, st) or []) if r["key"] not in dup]
    if ok:
        sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); if(g.checkRows) g.checkRows(ids,true); else ids.forEach(i=>g.checkRow(i,true,false,true))}", ok)
        chk = sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length")
        if chk != len(ok):
            raise Fail(f"계좌{oi + 1} 체크 {chk}줄 ≠ {fname} {len(ok)}줄 — 멈춤")
        if apply:
            sc.locator("button#TRANSDATA:visible").click()
            # 2026-12-12 창이 바뀜: '선택한 데이터를 전표전송하시겠습니까? 취소/확인(Tab)' 한 창(삭제전표 포함 칸은 꺼진 채). 옛 순서(확인→전표전송(Tab)→확인)도 받음
            sc.wait_for_timeout(1000)
            if sc.evaluate("""()=>[...document.querySelectorAll('input[type=checkbox]')].some(c=>c.offsetParent&&c.checked&&
                              /삭제전표를 포함/.test((c.closest('div')||{}).innerText||''))"""):
                raise Fail("전송 창 '삭제전표 포함' 칸이 켜져 있음 — 멈춤")
            click_dialog(sc, r"^\s*확인(\(Tab\))?\s*$")
            for t in (r"^\s*전표전송\(Tab\)\s*$", r"^\s*확인\s*$"):
                try:
                    click_dialog(sc, t, secs=4)
                except Fail:
                    pass
            bank_filter(sc, fname)
            left = len(sc.evaluate(BANK_ROWS, st) or [])
            msg += f" / {fname} {len(ok)}줄 전송 → 남은 {fname} {left}줄"
        else:
            sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
            msg += f" / {fname} {len(ok)}줄 (dry: 체크만 하고 풂)"
    else:
        msg += f" / {fname} 0줄" if fname == "가능" else ""
    return msg


# ── 카드·현금영수증 (사용자 지정 2026-12-05) ──
# 매입: 같은 거래처명 확정 전표가 있으면 그 유형·차변계정을 따른다. 없으면 구분(간이·면세)·업종(없으면 상호)으로 공제 판단,
#       공제 = 유형 57(카드)/61(현금), 불공제 = 3. 미추천 차변계정은 아래 묶음 → 회사 확정 전표 최다 계정 → 소모품비.
# 매출: 현금영수증은 확정 전표 최다 (Code·품명·차변·대변) 으로 맞춤. 카드 매출은 가능 그대로.
CARDCASH = ("신용카드", "신용카드(국세청)", "신용카드(카드사)", "현금영수증")
NOGONG_KW = ["주유", "LPG", "엘피지", "충전소", "정비", "카센터", "공업사", "세차", "타이어", "자동차", "주차",  # 차량유지비
             "택시", "버스", "지하철", "철도", "코레일", "항공", "고속도로", "톨게이트", "하이패스", "숙박", "호텔", "모텔", "여관", "여행",  # 여비·대중교통
             "유흥", "주점", "골프",  # 접대비
             "약국", "우체국", "정부", "시청", "구청", "군청", "주민센터", "행정복지", "공단", "세무서", "관공서",  # 약국·국가 등
             "미용", "이용원", "헤어", "네일", "세탁"]  # 이미용·세탁
ACCT_KW = [("82200", ["주유", "LPG", "엘피지", "충전소", "정비", "카센터", "공업사", "세차", "타이어", "자동차", "주차"]),
           ("81200", ["택시", "버스", "지하철", "철도", "코레일", "항공", "고속도로", "톨게이트", "하이패스", "숙박", "호텔", "모텔", "여관", "여행"]),
           ("81100", ["음식", "식당", "한식", "중식", "일식", "분식", "치킨", "피자", "카페", "커피", "제과", "베이커리", "편의점",
                      "마트", "슈퍼", "약국", "병원", "의원"]),
           ("83000", ["문구", "사무", "철물", "다이소", "생활용품"])]
DEFAULT_ACCT = "83000"  # 소모품비
NOGONG_ACCT = {"82200", "81200", "81300"}  # 차량유지비·여비교통비·접대비 → 불공제


def decide_buy(r, is_card, hist, default_cd):
    """매입 한 줄 → (유형, 차변계정코드 또는 None=그대로). r: nm 상호, biz 구분글씨, cate 업종, cha 차변계정 이름."""
    if r["nm"] in hist:
        return hist[r["nm"]]
    txt = f"{r['cate']} {r['nm']}"
    cha = None
    if r["cha"] in ("", "미추천", "None"):
        cha = next((cd for cd, kws in ACCT_KW if any(k in txt for k in kws)), default_cd or DEFAULT_ACCT)
    acct_nogong = re.search("차량유지|여비교통|접대", r["cha"]) or cha in NOGONG_ACCT
    gong = not re.search("간이|면세", r["biz"]) and not any(k in txt for k in NOGONG_KW) and not acct_nogong
    return ("57" if is_card else "61") if gong else "3", cha


CC_ROWS = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i); let biz='';
    try{biz=String((g.getDisplayValues(i)||{}).ty_biz||'')}catch(e){}
    r.push({i, key:v.da_sbook+'-'+v.sq_sbook, da:String(v.da_sbook), st:String(v.ty_jungstat), nm:String(v.nm_trade||'').trim(),
      biz, cate:String(v.bizcate||''), mth:String(v.ty_mth2), cha:String(v.nm_acctit_cha||''), chacd:String(v.cd_acctit_cha||''),
      gj:String(v.ty_gongjea), total:Number(v.mn_total)||0, dae:String(v.nm_acctit_dae||''), daecd:String(v.cd_acctit_dae||''), code:String(v.cd_trade||'').trim(), remark:String(v.nm_remark||'')})}
  return r}"""


# 현금 매출 이력(확정 전표)이 없는 회사의 대변계정 — 사람이 정함. 76번: 2026-12-05 사용자 '대변 상품매출(40100)', 품명=거래처명
SALES_ACCT = {76: "40100"}
# 올해 개업한 회사는 개업일부터(사용자 2026-12-05 '로드28 문정점은 개업일부터'). 76번 기수 2026.02.26~
OPEN_DAY = {76: "0226"}


def plan_cardcash(rows, item, side, since, sales_acct=None):
    """조회한 전체 줄 → (보낼 줄 목록, 고칠 칸 [(key, col, 값)], 요약). since = 'YYYYMMDD' 이후만 대상."""
    done = [r for r in rows if r["st"] == "2"]
    todo = [r for r in rows if r["st"] in ("1", "5") and r["da"] >= since]
    edits = []
    if side == "매입":
        hist = {}
        for nm in {r["nm"] for r in done}:
            c = collections.Counter((r["mth"], r["chacd"]) for r in done if r["nm"] == nm).most_common(1)[0][0]
            hist[nm] = c
        accts = collections.Counter(r["chacd"] for r in done if r["chacd"] not in ("", "None"))
        default_cd = accts.most_common(1)[0][0] if accts else None
        daes = collections.Counter(r["daecd"] for r in done if r["daecd"] not in ("", "None"))
        dae_cd = daes.most_common(1)[0][0] if daes else None  # 사용자 2026-12-06(29번): 미추천 대변 빈칸 → 확정 전표 대변(미지급금 25300)
        for r in todo:
            mth, cha = decide_buy(r, item != "현금영수증", hist, default_cd)
            if mth != r["mth"]:
                edits.append((r["key"], "ty_mth2", mth))
            if cha and cha != r["chacd"]:
                edits.append((r["key"], "nm_acctit_cha", cha))
            if r["st"] == "5" and r["daecd"] in ("", "None") and dae_cd:
                edits.append((r["key"], "nm_acctit_dae", dae_cd))
            if r["nm"] and r["remark"].strip() != r["nm"]:  # 사용자 2026-12-05: 매입 품명 = 거래처명
                edits.append((r["key"], "nm_remark", r["nm"]))
    elif item == "현금영수증" and not done and sales_acct:
        for r in todo:
            if r["daecd"] != sales_acct:
                edits.append((r["key"], "nm_acctit_dae", sales_acct))
            if r["nm"] and r["remark"].strip() != r["nm"]:
                edits.append((r["key"], "nm_remark", r["nm"]))
    elif item == "현금영수증" and done:
        # 계정은 확정 전표 최다. Code·품명은 거래처마다 달라서(임대: 호실·세입자) 합계가 같은 확정 줄이 한 곳일 때만.
        cha, dae = collections.Counter((r["chacd"], r["daecd"]) for r in done).most_common(1)[0][0]
        for r in todo:
            same = {(d["code"], d["remark"]) for d in done if d["total"] == r["total"] and d["code"]}
            pairs = [("nm_acctit_cha", r["chacd"], cha), ("nm_acctit_dae", r["daecd"], dae)]
            if len(same) == 1:
                code, remark = same.pop()
                pairs = [("cd_trade", r["code"], code), ("nm_remark", r["remark"], remark)] + pairs
            elif not r["code"]:
                r["check"] = "확인필요: 같은 금액 확정 거래처 " + ("없음" if not same else f"{len(same)}곳")
            for col, now, val in pairs:
                if val and val != "None" and now != val:
                    edits.append((r["key"], col, val))
    return todo, edits


REPORT = []  # 카드·현금 줄별 결과 → 끝에 엑셀 (35만원 이상 공제 = 노란색)
YELLOW_MIN = 350000


CC_STATES = {"확정가능", "전표확정", "중복전표", "미추천"}


CARD_REG_ROWS = """()=>{const g=Grids.getActiveGrid(); if(!g||!g.getColumns().some(c=>c.name==='nm_ftname')) return null;
  return [...Array(g.getItemCount()).keys()].map(i=>{const v=g.getValues(i); const t=k=>String(v[k]==null?'':v[k]).trim();
    return {i, co:t('nm_ftname'), t1:t('cd_trade1'), n1:t('nm_trade1'), ac:t('cd_acctit'), t2:t('cd_trade2')}})}"""


def card_reg_plan(rows):
    """빈 카드 줄 → 같은 카드사 줄의 (카드명, 결제계정, 결제거래처). 같은 카드사 줄 값이 하나로 안 모이면 Fail(사람)."""
    norm = lambda s: re.sub(r"\s", "", s.replace("（", "(").replace("）", ")"))
    plan = []
    for b in [r for r in rows if not r["t1"]]:
        same = [r for r in rows if r["t1"] and r["ac"] and r["t2"] and norm(r["co"]) == norm(b["co"])]
        pay = {(r["ac"], r["t2"]) for r in same}
        names = collections.Counter(r["n1"] for r in same if r["n1"])
        if len(pay) != 1 or not names:
            raise Fail(f"카드 등록: 같은 카드사 줄 {len(same)}개·결제 값 {len(pay)}가지 — 사람이 등록")
        plan.append((b["i"], names.most_common(1)[0][0], *pay.pop()))
    return plan


def card_register(sc, apply):
    """사용자 시연(2026-12-12): '신용카드매입 결제 계정 및 거래처등록' 창 빈 줄 — Code 칸 '+' → '등록(Tab)' → 거래처등록 창
    (코드 자동, 거래처명=같은 카드사 카드명, 카드번호는 비움) → 등록(tab) → 결제 계정과목·결제 거래처 = 같은 카드사 줄 코드(치고 Enter) → 창 '확인'."""
    dlg = sc.locator("._isDialog:visible", has_text="결제 계정 및 거래처등록").last
    dlg.locator("canvas").first.click(position={"x": 5, "y": 5}); sc.wait_for_timeout(300)  # 창 그리드를 active 로(머리줄)
    rows = sc.evaluate(CARD_REG_ROWS)
    if not rows:
        raise Fail("카드 등록 창 그리드를 못 읽음")
    plan = card_reg_plan(rows)
    if not apply:
        raise Fail(f"카드 등록 창: 빈 카드 {len(plan)}장 (dry: 등록 안 함)")
    box = dlg.locator("canvas").first.bounding_box()

    def cell(i, col):
        sc.evaluate("i=>{const g=Grids.getActiveGrid();g.setTopItem(Math.max(0,i-3))}", i); sc.wait_for_timeout(500)
        xy = sc.evaluate(FAST_XY, [i, col])
        if not xy:
            raise Fail(f"카드 등록 칸 위치 못 읽음({col})")
        sc.mouse.click(box["x"] + xy["x"], box["y"] + xy["y"]); sc.wait_for_timeout(700)

    val = lambda i, k: sc.evaluate("([i,k])=>String(Grids.getActiveGrid().getValues(i)[k]||'').trim()", [i, k])
    for i, name, ac, t2 in plan:
        cell(i, "cd_trade1"); sc.keyboard.type("+"); sc.wait_for_timeout(1200)
        sc.keyboard.press("Tab")
        sc.wait_for_timeout(1500)
        # 거래처등록 창: 코드(6자리 자동)·거래처명('+')·카드번호. 칸은 글씨(span)로 있다가 눌러야 입력칸이 됨(시연 2026-12-12)
        reg = sc.locator("button:visible", has_text="등록(tab)")
        plus = sc.locator("span:visible", has_text=re.compile(r"^\s*\+\s*$"))
        if reg.count() != 1 or plus.count() != 1:
            sc.screenshot(path=os.path.join(os.environ.get("TEMP", r"C:\hometax-axtax"), "card_reg_form.png"))
            raise Fail(f"거래처등록 창 모양이 다름(등록 버튼 {reg.count()}, '+' 칸 {plus.count()}) — 멈춤")
        plus.first.click(); sc.wait_for_timeout(600)
        sc.keyboard.press("Control+a"); sc.keyboard.type(name); sc.wait_for_timeout(400)  # 카드번호 칸은 건드리지 않음
        reg.first.click(); sc.wait_for_timeout(2500)
        if not val(i, "cd_trade1"):
            raise Fail("카드거래처 등록 뒤 Code 가 비어 있음 — 멈춤")
        for col, code in (("cd_acctit", ac), ("cd_trade2", t2)):
            cell(i, col); sc.keyboard.type(code); sc.wait_for_timeout(1500); sc.keyboard.press("Enter"); sc.wait_for_timeout(1200)
            if val(i, col).lstrip("0") != code.lstrip("0"):
                raise Fail(f"카드 등록 {col} 넣기 실패 — 멈춤")
    left = [r for r in sc.evaluate(CARD_REG_ROWS) or [] if not (r["t1"] and r["ac"] and r["t2"])]
    if left:
        raise Fail(f"카드 등록 뒤 빈 줄 {len(left)} — 멈춤")
    dlg.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(3000)
    return len(plan)


def cc_prepare(sc, side, mmdd, apply=False):
    """카드·현금 화면 조건 맞추고 조회. '데이터 없음' 창은 닫는다. 카드 등록 창은 apply 때 등록(card_register)."""
    def close_nodata():
        """불러오기 끝까지 기다린 뒤 아는 창만 닫는다: '데이터 없음', 봉사료→비과세 통합 안내(16번, LUXDialog 아님)."""
        for _ in range(60):
            if not sc.locator(".WSC_LUXFCircularProgress:visible").count():
                break
            sc.wait_for_timeout(500)
        sc.wait_for_timeout(500)
        for _ in range(3):
            b = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))
            if not b.count():
                return
            box = b.first.evaluate("e=>{let n=e;for(let i=0;i<8&&n.parentElement;i++){n=n.parentElement;if(n.innerText.length>30)break}return n.innerText}")
            if "현금매출명세서 신고분" in box:  # '확인하시겠습니까? 취소/확인' (2026-12-08 2번 현금영수증) — 보지 않고 '취소'
                c = sc.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$"))
                if c.count() != 1:
                    raise Fail(f"Z9 창 '취소' 버튼 {c.count()}개")
                c.first.click(); sc.wait_for_timeout(1000); continue
            if "매입 신용카드 안내" in box or "카드사의 카드번호가" in box:  # 15번: 등록 창 앞 안내 — '확인'만('다시보지않기' 안 누름)
                sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(2500); continue
            if "결제 계정 및 거래처등록" in box:
                print(f"    카드 등록 {card_register(sc, apply)}장", flush=True); continue
            if "조회 조건에 맞는 데이터가 없습니다" not in box and "비과세 항목으로 통합" not in box:
                raise Fail(f"모르는 창: {mask(box)[:80]}")
            b.first.click(); sc.wait_for_timeout(1000)
    close_nodata()
    slot = lambda t: sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text=re.compile(f"^{t}$"))).first
    g = slot("구분").locator(".fake_inputbox").first
    want = {"매출": "1", "매입": "2"}[side]
    if not g.inner_text().strip().startswith(want + "."):
        g.click(); sc.wait_for_timeout(400); sc.keyboard.type(want); sc.keyboard.press("Enter"); sc.wait_for_timeout(1500)
        close_nodata()
        if not g.inner_text().strip().startswith(want + "."):
            raise Fail(f"구분이 안 바뀜 ({g.inner_text().strip()})")
    try:
        set_start(sc, "0101")
    except Fail:  # 시작일 칸이 1월을 안 받는 회사(7·76번) → 대상 시작월부터(이력은 그 뒤 확정 전표만)
        set_start(sc, mmdd)
    slot("전표상태").locator(".fake_inputbox, [class*=select]").first.click(); sc.wait_for_timeout(800)
    for name in CC_STATES:
        cb = sc.locator("label:visible, li:visible", has_text=re.compile(f"^\\s*{name}\\s*$")).last
        on = cb.evaluate("e=>{const i=e.querySelector('input')||e.parentElement.querySelector('input');return i?i.checked:null}")
        if on is None:
            raise Fail(f"전표상태 '{name}' 칸을 못 찾음")
        if not on:
            cb.click(); sc.wait_for_timeout(300)
    sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(800)
    close_nodata()  # 조건만 바꿔도 저절로 조회돼 Z1 신고분 창이 '조회'를 가린다(2026-12-08 2번 현금매입)
    sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
    close_nodata()


SEND_BATCH = 200


def send_checked(sc, fix_ok=True):
    """체크된 줄 전표전송(오류검증 창이 '원본 부가세 0원' 이면 걸린 줄 목록을 돌려줌): #SendSlip → 확인 → 둘째 창('분개포함 전송' 골라짐 확인) → 전표전송(Tab) → 완료 '확인'. 완료 창 글을 돌려준다."""
    sc.locator("button#SendSlip:visible").click()
    click_dialog(sc, r"^\s*확인\s*$")
    opt = []
    for _ in range(16):  # 둘째 창이 늦게 뜰 수 있음(75번)
        sc.wait_for_timeout(500)
        opt = sc.evaluate(r"""()=>[...document.querySelectorAll('input[type=checkbox],input[type=radio]')].filter(i=>i.offsetParent)
          .map(i=>((i.closest('label')||i.parentElement).innerText.trim().slice(0,8))+'='+i.checked)""")
        if any(o.startswith("분개포함") for o in opt):
            break
    if sc.get_by_text("자동전표 오류검증").count():
        txt = sc.evaluate(r"""()=>{const ds=[...document.querySelectorAll('div')].filter(d=>d.offsetParent&&/자동전표 오류검증/.test(d.innerText)&&d.querySelectorAll('button').length>=2);
            const d=ds.sort((a,b)=>a.innerText.length-b.innerText.length)[0]; return d?d.innerText:''}""")
        # 사용자 2026-12-06: '원본 부가세 0원인데 과세유형' 창이면 걸린 줄을 불공제(3)로 고쳐 보낸다(모든 회사). 다른 오류(사업자번호·합계)는 사람.
        if not fix_ok or not re.search(r"원본에는\s*부가가치세\s*금액이\s*0원", txt):
            raise Fail("'자동전표 오류검증' 창(유형·사업자번호·합계 검증 오류) — 보내지 않고 멈춤, 사람 확인: " + mask(txt[-200:]))
        errs = sc.evaluate("""()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
            r.push({da:String(v.da_sbook),nm:String(v.nm_trade||'').trim(),total:Number(v.mn_total)||0})}return r}""")  # 창이 떠 있으면 활성 그리드 = 창 목록(CashBillErrorgrid)
        b = sc.locator("button:visible", has_text=re.compile(r"^\s*닫기\(esc\)\s*$"))
        if b.count() != 1:
            raise Fail("오류검증 창 '닫기' 버튼을 못 찾음")
        b.click(); sc.wait_for_timeout(1000)  # Esc 키는 쓰지 않는다
        return errs
    if "분개포함 전송=true" not in opt:
        raise Fail(f"'분개포함 전송' 이 안 골라짐 {opt} — 멈춤")
    click_dialog(sc, r"^\s*전표전송\(Tab\)\s*$", must="전송 대상 전표상태")
    return click_dialog(sc, r"^\s*확인\s*$", secs=120)


def send_cardcash(ctx, sa, idx, firm, item, side, mmdd, apply):
    cards = sa.locator("a.data_svc_card")
    hit = [k for k, t in enumerate(cards.all_inner_texts()) if parse_card(t)[:2] == (item, side)]
    if len(hit) != 1:
        raise Fail(f"{item}{side} 카드 {len(hit)}개")
    with ctx.expect_page(timeout=20000) as np:
        cards.nth(hit[0]).click()
    sc = np.value
    try:
        sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        if is_login(sc):
            raise SystemExit("로그인 화면 — 중단")
        # 화면이 마지막 조건을 기억한다 → 구분·시작일(1월, 이전 확정 전표를 이력으로)·전표상태(전표확정 포함)를 매번 맞춘다. 대상은 since 이후만.
        cc_prepare(sc, side, mmdd, apply)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(CC_ROWS)
        if rows is None:
            raise Fail("그리드를 못 잡음")
        since = f"{datetime.date.today().year}{mmdd}"
        todo, edits = plan_cardcash(rows, item, side, since, SALES_ACCT.get(idx))
        before = {r["key"]: r for r in rows}
        bad = 0
        if apply:
            groups = collections.defaultdict(list)
            for key, col, val in edits:
                groups[(col, val)].append(key)
            one = []
            # 유형은 카과(57) 먼저, 그다음 불공제만 일반(3) (사용자 시연 2026-12-12: 카드 화면도 '전체일괄변경' 창 '전표유형' 뜸)
            for (col, val), keys in sorted(groups.items(), key=lambda g: (g[0][0] != "ty_mth2", g[0][1] != "57")):
                if len(keys) >= BULK_MIN and ((item, side) == ("현금영수증", "매출") or col == "ty_mth2"):
                    try:
                        bad += bulk_set(sc, col, val, keys)
                    except BulkSkip as e:
                        one += [(k, col, val) for k in e.args[0]]
                else:
                    one += [(k, col, val) for k in keys]
            nm_keys = [k for k, c, v in one if c == "nm_remark" and k in before and v == before[k]["nm"]]
            if len(nm_keys) >= BULK_MIN:  # 매입 품명=거래처명 은 메뉴 한 번으로(2026-12-06), 안 맞은 줄만 한 칸씩
                left_nm = set(name_to_good(sc, nm_keys, {k: before[k]["nm"] for k in nm_keys}))
                one = [e for e in one if not (e[1] == "nm_remark" and e[0] in nm_keys and e[0] not in left_nm)]
            for n_ed, (key, col, val) in enumerate(one, 1):
                if n_ed % 20 == 0:
                    print(f"    고치는 중 {n_ed}/{len(one)} (못 고침 {bad})", flush=True)
                got = bank_cell(sc, key, col, val, grid="GRID_TOP")
                now = sc.evaluate(ROW_VAL, [key, EDIT_FIELD[col]])
                if got is None or now != str(val).strip():
                    bad += 1
        after = {r["key"]: r for r in sc.evaluate(CC_ROWS) or []} if apply else {}
        for r in todo:
            a_ = after.get(r["key"], r)
            plan_m = next((v for k2, c, v in edits if k2 == r["key"] and c == "ty_mth2"), r["mth"])
            plan_c = next((v for k2, c, v in edits if k2 == r["key"] and c == "nm_acctit_cha"), r["chacd"])
            fin_m = a_["mth"] if apply else plan_m
            REPORT.append([idx, firm, f"{item}{side}", r["da"], r["nm"], r["biz"], r["cate"], r["total"], r["gj"],
                           r["mth"], fin_m, r["cha"], a_["cha"] if apply else plan_c,
                           r.get("check") or ("고침" if any(k2 == r["key"] for k2, _, _ in edits) else "")])
        n_gong = sum(1 for k2, c, v in edits if c == "ty_mth2" and v != "3")
        n_ngong = sum(1 for k2, c, v in edits if c == "ty_mth2" and v == "3")
        n_cha = sum(1 for k2, c, v in edits if c != "ty_mth2")
        msg = f"{item}{side} 대상 {len(todo)}줄, 고칠 칸 {len(edits)}(공제로 {n_gong}·불공제로 {n_ngong}·기타 {n_cha})"
        if not apply:
            return msg + " (dry: 고치지 않음)"
        msg += f", 못 고침 {bad}"
        keys = {t["key"] for t in todo}
        ok_keys = [r["key"] for r in after.values() if r["key"] in keys and r["st"] == "1"]
        if not ok_keys:
            return msg + " / 보낼 가능 줄 0"
        sent, msgs, fixed = 0, [], 0
        while ok_keys:  # 1천 줄 넘게 한 번에 보내면 위하고 탭이 멈춘다(76번 1,475줄) → SEND_BATCH 줄씩 나눠 보낸다
            part = ok_keys[:SEND_BATCH]
            chk = sc.evaluate(CHECK_KEYS, part)
            if chk != len(part):
                raise Fail(f"체크 {chk}줄 ≠ 가능 {len(part)}줄 — 멈춤")
            res = send_checked(sc)
            if isinstance(res, list):  # 오류검증: 원본 부가세 0원인데 과세유형 → 그 줄만 불공제(3)로 고치고 다시 체크·전송
                sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)  # 활성 그리드를 본 화면으로 되돌림
                cur = sc.evaluate(CC_ROWS) or []
                for e in res:
                    hit = [r for r in cur if r["key"] in part and r["da"] == e["da"] and r["nm"] == e["nm"] and r["total"] == e["total"]]
                    if len(hit) != 1:
                        raise Fail(f"오류검증 줄과 맞는 줄 {len(hit)}개 — 멈춤")
                    got = bank_cell(sc, hit[0]["key"], "ty_mth2", "3", grid="GRID_TOP")
                    if got is None or sc.evaluate(ROW_VAL, [hit[0]["key"], "ty_mth2"]) != "3":
                        raise Fail("오류검증 줄 불공제로 못 고침 — 멈춤")
                print(f"    오류검증(원본 부가세 0원) {len(res)}줄 → 불공제(3)로 고침", flush=True)
                fixed += len(res)
                if sc.evaluate(CHECK_KEYS, part) != len(part):
                    raise Fail("다시 체크 실패 — 멈춤")
                res = send_checked(sc, fix_ok=False)
            msgs.append(res)
            sent += len(part)
            if len(ok_keys) > SEND_BATCH:
                print(f"    전송 {sent}/{sent + len(ok_keys) - len(part)}줄", flush=True)
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(4000)
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
            now_ok = [r["key"] for r in sc.evaluate(CC_ROWS) or [] if r["key"] in keys and r["st"] == "1"]
            if set(part) & set(now_ok):
                raise Fail(f"보낸 줄이 아직 가능으로 남음 — 멈춤 (보낸 {sent}줄)")
            ok_keys = now_ok
        return msg + (f" / 오류검증 불공제로 {fixed}줄" if fixed else "") + f" / 가능 {sent}줄 전송, 남은 가능 0 | 완료창: {msgs[-1][:60]}"
    finally:
        if not sc.is_closed():
            sc.close()


def write_report(tag):
    """카드·현금 줄별 결과 엑셀. 공제(57·61)이고 합계 35만원 이상이면 줄 전체 노란색."""
    if not REPORT:
        return None
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "카드현금"
    ws.append(["명단번호", "회사", "항목", "일자", "거래처", "구분", "업종", "합계", "국세청(1공제)", "유형 전", "유형 후",
               "차변 전", "차변 후", "고침"])
    yellow = PatternFill("solid", fgColor="FFFF00")
    for r in REPORT:
        ws.append(r)
        if r[10] in ("57", "61") and r[7] >= YELLOW_MIN:
            for c in ws[ws.max_row]:
                c.fill = yellow
    out = rf"C:\hometax-axtax\자동전표전송_카드현금_{tag}_{datetime.datetime.now():%Y%m%d_%H%M}.xlsx" if tag == "전송결과" else rf"C:\hometax-axtax\자동전표전송_카드현금_{tag}_{datetime.date.today():%Y%m%d}.xlsx"
    wb.save(out)
    return out


def selftest():
    r = dict(nm="OO주유소", biz="법인", cate="주유소", cha="미추천")
    assert decide_buy(r, True, {}, None) == ("3", "82200")
    assert decide_buy(dict(r, nm="OO문구", cate="문구", cha="(판)소모품비"), True, {}, None) == ("57", None)
    assert decide_buy(dict(r, nm="OO문구", cate="문구", biz="간이"), False, {}, None) == ("3", "83000")
    assert decide_buy(dict(r, nm="OO상사", cate=""), False, {}, "81100") == ("61", "81100")
    assert decide_buy(dict(r, nm="OO상회", cate="", cha="(판)접대비(기업업무추진비)"), True, {}, None) == ("3", None)
    assert decide_buy(dict(r, nm="같은곳"), True, {"같은곳": ("3", "81300")}, None) == ("3", "81300")
    row = dict(key="k", da="20261101", st="1", nm="OO문구", biz="법인", cate="문구", mth="57", cha="(판)소모품비", chacd="83000", remark="다른품명")
    assert ("k", "nm_remark", "OO문구") in plan_cardcash([row], "현금영수증", "매입", "20261001")[1]
    assert not [e for e in plan_cardcash([dict(row, remark="OO문구")], "현금영수증", "매입", "20261001")[1] if e[1] == "nm_remark"]
    srow = dict(row, st="5", daecd="", remark="", chacd="10100")
    assert set(e[1] for e in plan_cardcash([srow], "현금영수증", "매출", "20261001", "40100")[1]) == {"nm_acctit_dae", "nm_remark"}
    assert plan_cardcash([srow], "현금영수증", "매출", "20261001")[1] == []
    drow = dict(row, key="d", st="2", daecd="25300", da="20260901", remark="OO문구")
    assert ("k", "nm_acctit_dae", "25300") in plan_cardcash([dict(row, st="5", daecd=""), drow], "신용카드(카드사)", "매입", "20261001")[1]
    assert not [e for e in plan_cardcash([dict(row, daecd=""), drow], "신용카드(카드사)", "매입", "20261001")[1] if e[1] == "nm_acctit_dae"]
    assert BANK_SANG == {"출금": "미지급금", "입금": "미수금"}
    C = lambda i, co, t1="", n1="", ac="", t2="": dict(i=i, co=co, t1=t1, n1=n1, ac=ac, t2=t2)
    assert card_reg_plan([C(0, "(주)국민은행", "1", "(주)국민은행", "262", "9"), C(1, "（주）국민은행", "2", "(주)국민은행", "262", "9"), C(2, "(주)국민은행")]) == [(2, "(주)국민은행", "262", "9")]
    try:
        card_reg_plan([C(0, "롯데", "1", "롯데", "262", "8"), C(1, "롯데", "2", "롯데", "253", "8"), C(2, "롯데")]); assert False
    except Fail:
        pass  # 같은 카드사 결제 값이 둘이면 사람
    S = lambda st, dep=0, wd=0, sang="", code="", good="": dict(st=st, dep=dep, wd=wd, sang=sang, code=code, good=good)
    sh = sang_hist([[S("2", dep=1, sang="외상매출금", code="A"), S("2", dep=1, sang="외상매출금", code="A"), S("2", dep=1, sang="미수금", code="A"),
                     S("2", wd=1, sang="외상매입금", good="월세"), S("1", wd=1, sang="외상매입금", code="B"), S("2", wd=1, sang="보통예금", code="C")]])
    assert pick_sang("입금", "A", "", sh) == "외상매출금"      # 같은 거래처 많이 쓴 쪽
    assert pick_sang("출금", "", "월세", sh) == "외상매입금"    # 거래처 없으면 같은 적요
    assert pick_sang("출금", "B", "", sh) == "미지급금"         # 전송완료 아닌 줄은 이력 아님 → 기본
    assert pick_sang("출금", "C", "", sh) == "미지급금"         # 허용 계정 밖 이력은 무시
    assert trade_hist([[dict(good="가", code="1", st="2"), dict(good="가", code="1", st="1"), dict(good="나", code="1", st="2"), dict(good="나", code="2", st="2"), dict(good="다", code="3", st="3")]]) == {"가": "1"}
    R = lambda k, d, st, dep=0, wd=0, t="": dict(key=k, d=d, st=st, dep=dep, wd=wd, t=t)
    assert transfer_dups([[R("a1", "20261105", "1", dep=500), R("a2", "20261105", "4", dep=500), R("a3", "20261106", "2", dep=70)],
                          [R("b1", "20261105", "2", wd=500), R("b2", "20261106", "1", wd=70), R("b3", "20261107", "1", wd=500)]]) == ({0: ["a1"]}, {1: [("b1", 0)]})
    assert transfer_dups([[R("a1", "20261105", "4", dep=9)], [R("b0", "20261105", "3", wd=9), R("b4", "20261105", "4", wd=9)]]) == ({}, {})  # 이미 제외·중복인 출금은 짝 아님
    # 거래시각이 다르면 짝 아님(하이패스 12:04 출금 ↔ 18:56 이체 입금), 같은 시각만
    assert transfer_dups([[R("a1", "20261012", "4", dep=5, t="10-12 18:56")],
                          [R("h", "20261012", "1", wd=5, t="10-12 12:04"), R("x", "20261012", "5", wd=5, t="10-12 18:56")]]) == ({0: ["a1"]}, {1: [("x", 0)]})
    assert acct_codes(["(00123)대구은행 980[5012345]", "이상한글"]) == ["00123", None]
    assert same_code("0000000123", "00123") and not same_code("", "0") and not same_code("0000000124", "00123")
    assert parse_card("전자세금계산서 수집한 데이터가 없습니다. 매출 0건") == ("전자세금계산서", "매출", None, "", 0)
    assert parse_card("전자세금계산서 2026.12.04 2026.11.20~ 2026.11.20 매입 1건") == (
        "전자세금계산서", "매입", "2026.12.04", "2026.11.20~2026.11.20", 1)
    assert parse_card("현금영수증 2026.12.04 2026.02.27~ 2026.12.03 매출 1,475건")[1::3] == ("매출", 1475)
    assert parse_card("통장 2026.12.04 2026.11.17~ 2026.12.02 58건") == ("통장", "", "2026.12.04", "2026.11.17~2026.12.02", 58)
    assert norm("（재）한국대학봉사회") == norm("(재)한국대학봉사회 ") == "한국대학봉사회"
    assert norm("[본점] 세무법인 역삼") == norm("세무법인역삼") != norm("세무법인 역삼(본지점통합)") + "x"
    mc = re.search(r"거래처\s+(\d+)\s+[\d,]+\s*건", "변경항목 변경내용 건수 거래처 12345 11 건 위의 항목")  # 일괄변경 창 거래처 코드 비교(71번)
    assert mc and int(mc.group(1)) == int("012345")
    assert PICK_MARK[68][0] in "대표50%,김은정" and PICK_MARK[68][1] in "비대표50%,김은정개인"  # 68번: 줄2('비대표50%')는 빼야 함
    assert left_counts("통장 계좌1 미추천 2줄(입금0·출금2, 코드없음 0) / 가능 3줄 ; 계좌2 미추천 0줄 / 가능 1줄") == ("통장", 6)
    assert left_counts("통장 계좌1 미추천 0줄(입금0·출금0, 코드없음 0, 이력코드 0) / 이체중복 입금 1줄 (dry: 확정제외 대상) / 중복 2줄 (dry: 확정제외 대상) / 가능 0줄") == ("통장", 3)
    assert left_counts("신용카드(카드사)매입 대상 15줄, 고칠 칸 28") == ("신용카드(카드사)매입", 15)
    assert left_counts("전자세금계산서매입 확정가능 62줄 (dry)") == ("전자세금계산서매입", 62)
    import tempfile
    global LEFT_XLSX
    keep, LEFT_XLSX = LEFT_XLSX, os.path.join(tempfile.mkdtemp(), "left_{d}.xlsx")
    write_left([(1, "법인", "가", {"통장": 2}, ""), (2, "개인", "나", {}, "자료 없음")])
    write_left([(2, "개인", "나", {"현금영수증매출": 5}, "")], merge=True)
    assert load_left() == {1, 2}
    write_left([(2, "개인", "나", {}, "")], merge=True)
    assert load_left() == {1}
    write_left([(2, "개인", "나", {}, "")])  # 전체 조회는 통째로 새로
    assert load_left() == set()
    LEFT_XLSX = keep
    print("selftest 통과")


LEFT_ITEMS = ["전자세금계산서매출", "전자세금계산서매입", "전자계산서매출", "전자계산서매입", "통장", "신용카드매출",
              "신용카드(국세청)매입", "신용카드(카드사)매입", "현금영수증매출", "현금영수증매입"]
LEFT_XLSX = r"C:\hometax-axtax\자동전표전송_남은줄_{d}.xlsx"


def left_counts(msg):
    """미리보기 한 항목 글 → (항목, 남은 줄). 통장 = 가능+미추천, 카드·현금 = 대상, 전자 = 확정가능."""
    it = next((i for i in sorted(LEFT_ITEMS, key=len, reverse=True) if msg.startswith(i)), None)
    if not it:
        return None, 0
    if it == "통장":
        # 확정제외할 중복(이체 입금·그냥 중복)도 남은 줄로 센다 — 안 세면 --left 가 그 회사를 빼먹음(2026-12-21 6번)
        return it, sum(int(x) for x in re.findall(r"(?:가능|미추천|중복 입금|/ 중복) (\d+)줄", msg))
    m = re.search(r"(?:확정가능|대상) (\d+)줄", msg)
    return it, int(m.group(1)) if m else 0


def write_left(rows, merge=False):
    """--dry 끝: 회사별 남은 줄 엑셀(노란 칸 = 남음) + 남은 회사 번호. 다음 단계 = --apply --left.
    merge(--rows 로 일부만 조회) = 오늘 엑셀의 다른 회사 줄은 그대로 두고 조회한 회사 줄만 바꿈(전체표가 몇 곳짜리로 덮이지 않게)."""
    path = LEFT_XLSX.format(d=f"{datetime.date.today():%Y%m%d}")
    if merge and os.path.exists(path):
        new = {r[0] for r in rows}
        old = [(r[0], r[1], r[2], {LEFT_ITEMS[i]: v for i, v in enumerate(r[4:4 + len(LEFT_ITEMS)]) if isinstance(v, int)}, r[3] or "")
               for r in openpyxl.load_workbook(path, read_only=True).active.iter_rows(min_row=2, values_only=True)
               if isinstance(r[0], int) and r[0] not in new]
        rows = sorted(old + list(rows), key=lambda r: r[0])
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "회사별 남은 줄"
    ws.append(["번호", "구분", "상호", "비고"] + LEFT_ITEMS)
    y = PatternFill("solid", fgColor="FFFF00")
    for idx, kind, name, cnt, note in rows:
        ws.append([idx, kind, name, note] + [cnt.get(i, "") for i in LEFT_ITEMS])
        for c in ws[ws.max_row][4:]:
            if isinstance(c.value, int) and c.value > 0:
                c.fill = y
    ws.append([]); ws.append(["합계(줄)", "", "", ""] + [sum(r[3].get(i, 0) for r in rows) for i in LEFT_ITEMS])
    out = LEFT_XLSX.format(d=f"{datetime.date.today():%Y%m%d}")
    try:
        wb.save(out)
    except PermissionError:  # 엑셀로 열려 있으면 40분 결과를 잃지 않게 다른 이름(--left 는 원래 이름만 읽음 → 닫고 이름 바꾸기)
        out = out.replace(".xlsx", f"_{datetime.datetime.now():%H%M}.xlsx"); wb.save(out)
    return out


def load_left():
    """오늘 --dry 가 만든 남은 줄 엑셀에서 남은 줄이 있거나 멈춤·오류 난 회사 번호. 오늘 것이 없으면 멈춤(자료가 바뀜)."""
    path = LEFT_XLSX.format(d=f"{datetime.date.today():%Y%m%d}")
    try:
        ws = openpyxl.load_workbook(path, read_only=True).active
    except FileNotFoundError:
        raise SystemExit("오늘 --dry 남은 줄 엑셀이 없음 — 먼저 --dry")
    return {r[0] for r in ws.iter_rows(min_row=2, values_only=True)
            if isinstance(r[0], int) and (any(isinstance(v, int) and v > 0 for v in r[4:]) or re.search(r"멈춤|오류", str(r[3] or "")))}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--survey", action="store_true")
    ap.add_argument("--dry", action="store_true", help="전송 미리보기: 확정가능 줄 체크까지만")
    ap.add_argument("--apply", action="store_true", help="실제 전송 (사람이 '실제 전송' 한 뒤)")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--items", nargs="*", default=[], help="이 항목만 (예: 통장 / 전자세금계산서 전자계산서)")
    ap.add_argument("--left", action="store_true", help="오늘 --dry 에서 남은 줄이 있던 회사만(--apply 와 함께)")
    ap.add_argument("--from-month", type=int, help="법인·개인 모두 이 달부터 (기본 START_MONTH, 2026-12-08 사용자 10월)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if a.survey + a.dry + a.apply != 1:
        raise SystemExit("--survey / --dry / --apply 중 하나")
    if a.left:
        a.rows = sorted(load_left() | set(a.rows))
        if not a.rows:
            raise SystemExit("오늘 --dry 기준 남은 회사 없음")
    targets = load_targets(set(a.rows))
    tag = "현황" if a.survey else "미리보기" if a.dry else "전송결과"
    stamp = f"{datetime.datetime.now():%Y%m%d_%H%M}" if tag == "전송결과" else f"{datetime.date.today():%Y%m%d}"  # 같은 날 다시 돌려도 전송 기록이 덮이지 않게(2026-12-06)
    out = rf"C:\hometax-axtax\자동전표전송_{tag}_{stamp}.txt"
    print(f"대상 {len(targets)}곳 / {tag} / 결과 {out}")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p, open(out, "w", encoding="utf-8") as f:
        f.write("번호\t구분\t상호\t항목\t매출매입\t최종수집일\t기간\t건수\n")
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        left_rows = []
        for k, (idx, kind, name, biz) in enumerate(targets):
            if k:
                time.sleep(random.uniform(2, 5))
            sa = None
            try:
                sa = open_smarta(ctx, mains[0], biz, name, idx)
                cards = survey(sa)
                has = [c for c in cards if c[4] > 0]
                if not a.survey and has:
                    mmdd = OPEN_DAY.get(idx) or f"{(a.from_month or START_MONTH[kind]):02d}01"
                    res = []
                    for c in has:
                        if a.items and c[0] not in a.items:
                            continue
                        if c[0] == "통장":
                            try:
                                res.append(send_bank(ctx, sa, mmdd, a.apply))
                            except Fail as e:
                                res.append(f"통장 멈춤: {e}")
                        elif c[0] in CARDCASH and c[1]:
                            try:
                                res.append(send_cardcash(ctx, sa, idx, name, c[0], c[1], mmdd, a.apply))
                            except Fail as e:
                                res.append(f"{c[0]}{c[1]} 멈춤: {e}")
                        elif c[0] in SIMPLE and c[1]:
                            try:
                                res.append(send_simple(ctx, sa, c[0], c[1], mmdd, a.apply))
                            except Fail as e:
                                res.append(f"{c[0]}{c[1]} 멈춤: {e}")
                        else:
                            res.append(f"{c[0]}{c[1]} {c[4]}건 — 아직 코드 없음(사람)")
                    for r_ in res:
                        f.write(f"{idx}\t{kind}\t{name}\t결과\t\t\t\t{r_}\n")
                    cnt = dict(x for x in map(left_counts, res) if x[0])
                    left_rows.append((idx, kind, name, cnt, " / ".join(r_[:80] for r_ in res if re.search(r"멈춤|오류|코드 없음", r_))))
                    print(f"[명단 {idx}번] {kind} " + " | ".join(res), flush=True)
                    continue
                for c in cards:
                    f.write(f"{idx}\t{kind}\t{name}\t{c[0]}\t{c[1]}\t{c[2] or ''}\t{c[3]}\t{c[4]}\n")
                msg = f"{kind} 자료있는 항목 {len(has)}개: " + ", ".join(f"{c[0]}{c[1]} {c[4]}건(최종 {c[2]})" for c in has) if has else f"{kind} 처리할 자료 없음 — 건너뜀"
            except SystemExit:
                raise
            except Fail as e:
                msg = f"건너뜀: {e}"
            except Exception as e:
                import traceback  # 어디서 났는지 줄 번호만(값은 안 찍힘)
                where = [f"{fs.lineno}:{fs.name}" for fs in traceback.extract_tb(e.__traceback__) if fs.filename.endswith("wehago_autoslip_send_axtax.py")]
                msg = f"오류: {str(e).splitlines()[0][:120]} @ {' > '.join(where[-3:])}"
            finally:
                if sa and not sa.is_closed():
                    sa.close()  # SmartA 탭은 거래처마다 닫는다
            f.flush()
            left_rows.append((idx, kind, name, {}, msg if re.search(r"멈춤|오류|건너뜀: ", msg) else "자료 없음"))
            print(f"[명단 {idx}번] {msg}", flush=True)
            if REPORT:
                write_report(tag)  # 회사마다 덮어써서 중간에 멈춰도 남게
    if a.dry and left_rows:
        lx = write_left(left_rows, merge=bool(a.rows))
        n_left = [r[0] for r in left_rows if any(v > 0 for v in r[3].values()) or re.search(r"멈춤|오류", r[4])]
        print(f"남은 줄 엑셀 {lx} — 남은·멈춘 회사 {len(n_left)}곳 {n_left} → 다음: --apply --left")
    rep = write_report(tag)
    if rep:
        print(f"카드·현금 줄별 결과 {rep} (35만원 이상 공제 = 노란색)")


if __name__ == "__main__":
    main()
