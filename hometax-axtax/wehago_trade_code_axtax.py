# -*- coding: utf-8 -*-
"""명령: "채권채무코드" (2026-12-07 사용자 지정, 화면지도 섹션 34)
위하고 일반전표입력(SABK0102)의 채권·채무 계정 줄 중 거래처 코드가 빈 줄(공백만 든 칸 포함)에 거래처 코드를 건다.
  ① 적요 기준: 같은 계정에서 거래처가 붙은 줄 중 적요가 같은(NFKC·공백무시·대문자) 줄의 거래처가 딱 하나면 → '적요'
  ② 금액 참고: ①이 안 되면 매입매출장(SABK0116) 합계금액이 같은, 그날 이전 전표 거래처가 하나면 → '금액'(정확도 약 65%, 사람 승인 때만)
  ②' 미수금·미지급금은 ② 대신 매입매출전표입력(SABK0103) 분개에 같은 계정·같은 금액 줄이 있는, 그날 이전 전표의 거래처가 하나면 → '전표'
     (금액 같은 전표만 줄을 눌러 분개 읽음, 캐시 sabk0103_분개_상호_연도.json, 사람 승인 때만 --apply --amount. 2026-12-08 사용자 지정)
  계정: ACCTS(외상매출금·받을어음·대여금·미수금·선급금·가지급금·외상매입금·지급어음·미지급금·가수금·선수금·차입금·미지급비용). 외상매입금은 보통 매입매출전표에서 생겨 일반전표엔 없음.
사용: python -I wehago_trade_code_axtax.py --firm 트레이드콤                    점검(읽기만) — 줄마다 적요/금액/없음, 결과 파일
      python -I wehago_trade_code_axtax.py --firm 트레이드콤 --apply            '적요' 줄만 넣기(하루씩 모아 넣고 재조회 확인)
      python -I wehago_trade_code_axtax.py --firm 트레이드콤 --apply --amount   '금액' 줄도(★사람이 후보를 보고 승인한 뒤)
      [--ref 01-09] 참고할 달(기본=조회 기간 전체)  [--target 10-12] 고칠 달(기본=전체)  [--year 2026]  --selftest
쓰기는 칸마다 편집칸이 빈칸일 때만(wehago_research_salary_axtax.edit), Esc 안 씀. 상호·금액은 결과 파일에만."""
import sys, os, re, json, time, argparse, datetime, unicodedata, collections
from playwright.sync_api import sync_playwright

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
import wehago_card_cash_match_axtax as wm

sys.stdout.reconfigure(encoding="utf-8")
ACCTS = {   # 채권·채무 계정 앞자리 → (이름, 금액 대조할 매입매출장 ty_mth: 1매출 / 2매입 / None 대조 안 함)
    "108": ("외상매출금", "1"), "110": ("받을어음", "1"), "114": ("단기대여금", None), "120": ("미수금", "1"), "131": ("선급금", "2"),
    "134": ("가지급금", None), "179": ("장기대여금", None), "251": ("외상매입금", "2"), "252": ("지급어음", "2"), "253": ("미지급금", "2"),
    "257": ("가수금", None), "259": ("선수금", "1"), "260": ("단기차입금", None), "262": ("미지급비용", None), "293": ("장기차입금", None)}
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "채권채무코드")
AMT_LOG = os.path.join(OUT, "금액으로넣은줄.json")   # [[날짜, 전표, 계정, 적요]] — 금액 짐작으로 넣은 줄은 적요 기준으로 안 씀(짐작이 번지지 않게)
GENERIC = re.compile(r"전기이월|누락|착오|차액|오류|상계|\?")   # 거래처를 가리키지 않는 적요 — 적요 기준에서 빼고 사람에게
say = W.say


def key(s):
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s or ""))).upper()


def blank(r):
    return not (r.get("cd_trade") or "").strip()   # 공백만 든 칸도 빈칸 (처음엔 이걸 놓쳐 1~9월 27줄을 못 봄)


def code10(c):
    c = str(c or "").strip()
    return f"{int(c):010d}" if c.isdigit() else c   # 매입매출장은 6자리, 일반전표는 10자리


def amt(r):
    return int(r.get("mn_bungae2") or 0) or int(r.get("mn_bungae1") or 0)


def room_clash(remark, name):
    """적요와 거래처 이름에 호수(3~4자리 숫자)가 둘 다 있는데 다르면 True — 임대업(한국대학봉사회 '426호관리비'→'620호 …')에서 확인"""
    a = re.findall(r"\d{3,4}", key(remark)[:6])
    b = re.findall(r"(\d{3,4})호", unicodedata.normalize("NFKC", str(name or "")))
    return bool(a and b and a[0] != b[0])


def mon(r):
    return int(str(r["da_date"])[4:6])


# ---------- 판단 (브라우저 없음) ----------
def plan(rows, sales, ref=None, target=None, guessed=()):
    """rows=일반전표 줄, sales=매입매출장 줄. ref/target=달 집합(None=전체). guessed=금액으로 넣은 줄 (날짜, 전표, 계정, 적요키).
    → [{줄 정보, 상태: 적요/금액/금액여럿/일반적요/없음, 코드, 후보}], {계정: 금액대조 시험 Counter}"""
    out, tests = [], {}
    gs = {(int(d), int(n), str(a), key(rm)) for d, n, a, rm in guessed}
    for p, (_, mth) in ACCTS.items():
        G = [r for r in rows if str(r.get("cd_acctit", "")).startswith(p)]
        hist = collections.defaultdict(set)
        for r in G:
            if (not blank(r) and (ref is None or mon(r) in ref) and not GENERIC.search(str(r.get("nm_remark") or ""))
                    and (int(r["da_date"]), int(r["no_acct"]), r["cd_acctit"], key(r.get("nm_remark"))) not in gs):
                hist[key(r.get("nm_remark"))].add((code10(r["cd_trade"]), r.get("nm_trade")))
        by = collections.defaultdict(list)
        for s in sales:
            if mth and s.get("ty_col") is None and str(s.get("ty_mth")) == mth:
                by[int(s.get("mn_sum") or 0)].append(s)
        cand = lambda r: {(code10(s.get("cd_trade")), s.get("nm_trade")) for s in by.get(amt(r), []) if str(s.get("da_date")) <= str(r["da_date"])}
        t = collections.Counter()   # 금액 대조가 맞는지 거래처 있는 줄로 시험
        for r in G:
            if not blank(r):
                c = cand(r)
                t["후보0" if not c else "여럿" if len(c) > 1 else "같음" if list(c)[0][0] == code10(r["cd_trade"]) else "다름"] += 1
        tests[p] = t
        amt_ok = t["같음"] >= 0.7 * (t["같음"] + t["다름"]) if t["같음"] + t["다름"] >= 10 else True   # 시험 정확도 70% 미만이면 금액 후보 안 냄(한국대학봉사회 미수금 7%)
        for r in G:
            if not blank(r) or (target and mon(r) not in target):
                continue
            h, c = hist.get(key(r.get("nm_remark")), set()), cand(r)
            if GENERIC.search(str(r.get("nm_remark") or "")):
                st, src = "일반적요", set()   # 조정·메모 줄 — 거래처를 정하지 않음
            else:
                st, src = ("호수다름", h) if len(h) == 1 and room_clash(r.get("nm_remark"), list(h)[0][1]) else ("적요", h) if len(h) == 1 else ("금액", c) if len(c) == 1 and amt_ok else ("금액여럿", c) if c and amt_ok else ("없음", set())
            out.append({"date": r["da_date"], "no": r["no_acct"], "acct": r["cd_acctit"], "gubn": r.get("ty_gubn"), "remark": r.get("nm_remark"),
                        "amt": amt(r), "상태": st, "code": list(src)[0][0] if len(src) == 1 else None, "후보": sorted([list(x) for x in src], key=str)})
    return out, tests


SLIP = ("120", "253")   # 미수금·미지급금은 매입매출전표입력(SABK0103) 분개를 보고 거래처를 찾는다(2026-12-08 사용자 지정)
CACHE = os.path.join(OUT, "sabk0103_분개_{firm}_{year}.json")   # {sq_acttax1: [dt_modify, [[계정, 차변, 대변, 거래처코드, 거래처]]]}


def slip_need(lines, slips):
    """분개를 봐야 할 매입매출전표 sq — 금액(합계 또는 공급가액)이 같고 그 줄 날짜 이전."""
    last = collections.defaultdict(str)
    for r in lines:
        last[amt(r)] = max(last[amt(r)], str(r["da_date"]))
    return {str(s["sq_acttax1"]) for s in slips for a in {int(s.get("mn_sum") or 0), int(s.get("mn_won") or 0)} if a in last and str(s["da_date"]) <= last[a]}


def slip_cands(r, slips, det, pfx):
    """r 과 금액이 같은, 그날 이전 매입매출전표 중 분개에 같은 계정(pfx)·같은 금액 줄이 있는 것의 거래처들."""
    a, out = amt(r), set()
    for s in slips:
        if str(s["da_date"]) <= str(r["da_date"]) and a in (int(s.get("mn_sum") or 0), int(s.get("mn_won") or 0)):
            for acct, d1, d2, cd, nm in det.get(str(s["sq_acttax1"]), [None, []])[1]:
                if str(acct).startswith(pfx) and a in (int(d1 or 0), int(d2 or 0)) and str(cd or "").strip():
                    out.add((code10(cd), nm))
    return out


def read_slips(sa, year, upto, want, firm):
    """SABK0103 을 같은 탭에서 열어 1~upto월 한 달씩 조회, 필요한 전표만 줄을 눌러 분개를 읽음(캐시). → (전표 목록, {sq: [dt_modify, 분개]})"""
    import ilove_slip_axtax as L
    L.YEAR = year
    path = CACHE.format(firm=firm, year=year)
    det = json.load(open(path, encoding="utf-8")) if os.path.exists(path) else {}
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    if "SABK0103" not in sa.url:
        raise W.Stop("매입매출전표입력으로 못 옮김")
    L.cancel_cfg(sa)
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    slips, n = [], 0
    for m in range(1, upto + 1):
        rows, _ = L.query(sa, m)
        slips += rows
        for s in rows:
            sq = str(s["sq_acttax1"])
            if not want(s) or (sq in det and det[sq][0] == s.get("dt_modify")):
                continue
            i = L.row_index(sa, sq)
            for _ in range(2):   # 이미 고른 줄이면 요청이 안 나감 → 다른 줄로 옮겼다 다시
                try:
                    with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url, timeout=8000) as rr:
                        sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {i}, column: 'nm_trade'}})")
                    break
                except Exception:
                    sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {0 if i else 1}, column: 'nm_trade'}})"); sa.wait_for_timeout(1500)
            else:
                raise W.Stop(f"{m}월 전표 분개를 못 읽음")
            b = json.loads(rr.value.body()); ls = b["resultData"] if isinstance(b, dict) else b
            det[sq] = [s.get("dt_modify"), [[l.get("cd_acctit"), l.get("mn_bungae1"), l.get("mn_bungae2"), l.get("cd_trade"), l.get("nm_trade")] for l in ls]]
            n += 1; sa.wait_for_timeout(400)
        json.dump(det, open(path, "w", encoding="utf-8"), ensure_ascii=False)
    return slips, det, n


def selftest():
    R = lambda d, acct, rem, code="", a=100, g="4": {"da_date": d, "no_acct": 1, "cd_acctit": acct, "nm_remark": rem, "cd_trade": code, "mn_bungae2": a, "ty_gubn": g}
    rows = [R(20260105, "10800", "KIM A", "0000000001"), R(20261001, "10800", "ＫＩＭ　Ａ", "          "),   # 전각·공백 칸 → 적요로 찾음
            R(20260105, "10800", "갑", "0000000002"), R(20260106, "10800", "갑", "0000000003"), R(20261002, "10800", "갑"),   # 후보 둘 → 금액으로
            R(20261003, "10800", "을", a=555), R(20261004, "10800", "병", a=777),
            R(20260201, "25300", "KIM A", "0000000009"), R(20261005, "25300", "KIM A")]   # 계정별로 따로 본다
    sales = [{"ty_col": None, "ty_mth": 1, "mn_sum": 555, "cd_trade": "000044", "da_date": "20260901"},
             {"ty_col": None, "ty_mth": 1, "mn_sum": 777, "cd_trade": "000044", "da_date": "20261201"}]   # 777 은 입금 뒤 매출 → 후보 아님
    out, _ = plan(rows, sales)
    got = [(o["date"], o["상태"], o["code"]) for o in out]
    assert got == [(20261001, "적요", "0000000001"), (20261002, "없음", None), (20261003, "금액", "0000000044"), (20261004, "없음", None),
                   (20261005, "적요", "0000000009")], got
    out, _ = plan(rows, sales, ref={2})   # 참고 달 제한
    assert [o["상태"] for o in out if o["acct"] == "10800"][0] == "없음"
    out, _ = plan(rows, sales, target={10})
    assert len(out) == 5
    assert key("Ｋａｎ　ＥＬＥＮＡ") == "KANELENA" and code10("000305") == "0000000305"
    rows2 = [R(20260105, "10800", "입금누락?", "0000000001"), R(20260805, "10800", "입금누락?"),   # 일반 적요 → 안 정함
             R(20261203, "10800", "조암X", "0000000005"), R(20261127, "10800", "조암X")]           # 금액 짐작 줄은 기준 아님
    assert room_clash("426호관리비", "620호 한나은") and not room_clash("４１３김혜민", "413호 김혜민") and not room_clash("이기운", "420호 이동영")
    out, _ = plan(rows2, [], guessed=[[20261203, 1, "10800", "조암X"]])
    assert [o["상태"] for o in out] == ["일반적요", "없음"], out
    g = [R(20261001, "10800", "A"), R(20261001, "10800", "A", "0000000001"), R(20261002, "10800", "A")]
    t = {"date": 20261002, "no": 1, "acct": "10800", "gubn": "4", "remark": "Ａ", "amt": 100}
    assert find_pos(g, [t]) == [2]   # 날짜까지 맞는 빈 줄만
    try:
        find_pos(g, [t, t]); raise AssertionError("같은 줄 두 번")
    except W.Stop:
        pass
    s = [{"sq_acttax1": 1, "da_date": 20260701, "mn_sum": 110, "mn_won": 100}, {"sq_acttax1": 2, "da_date": 20260801, "mn_sum": 110, "mn_won": 100},
         {"sq_acttax1": 3, "da_date": 20260702, "mn_sum": 110, "mn_won": 100}]
    det = {"1": [None, [["83100", 100, 0, "000007", "갑"], ["25300", 0, 110, "000007", "갑"]]],
           "2": [None, [["25300", 0, 110, "000008", "을"]]],                 # 입금 뒤 전표 → 후보 아님
           "3": [None, [["10100", 0, 110, "000009", "병"]]]}                 # 미지급금 분개 아님 → 후보 아님
    ln = {"da_date": 20260710, "mn_bungae1": 110}
    assert slip_cands(ln, s, det, "253") == {("0000000007", "갑")} and slip_cands(ln, s, det, "120") == set()
    assert slip_need([ln], s) == {"1", "3"}
    print("selftest 통과")


# ---------- 위하고 ----------
def months(arg):
    if not arg:
        return None
    a, _, b = arg.partition("-")
    return set(range(int(a), int(b or a) + 1))


def find_pos(rows, items):
    """items 줄의 그리드 위치. 조건(날짜·전표·계정·구분·적요·금액·빈칸)에 맞는 줄이 딱 하나가 아니면 멈춤."""
    pos = []
    for t in items:
        hit = [i for i, r in enumerate(rows) if r.get("da_date") == t["date"] and r.get("no_acct") == t["no"] and r.get("cd_acctit") == t["acct"]
               and r.get("ty_gubn") == t["gubn"] and key(r.get("nm_remark")) == key(t["remark"]) and blank(r) and amt(r) == t["amt"] and i not in pos]
        if len(hit) != 1:
            raise W.Stop(f"{t['date']} 전표 {t['no']} 맞는 줄 {len(hit)}개 — 멈춤")
        pos.append(hit[0])
    return pos


def apply_all(sa, rows, items, last, log, on_done):
    """이미 띄운 1년치 그리드에서 바로 넣고(줄마다 그 자리 줄이 맞는지 먼저 확인), 끝에 1년치 한 번 재조회로 모두 확인.
    (전에는 하루씩 두 번 조회해 한 줄 약 30초 — 2026-12-07 한국대학봉사회 8줄 4분)"""
    pos = find_pos(rows, items)
    for t, i in zip(items, pos):
        r = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
        if not (r.get("da_date") == t["date"] and r.get("no_acct") == t["no"] and key(r.get("nm_remark")) == key(t["remark"]) and blank(r)):
            raise W.Stop(f"{i}번 줄이 {t['date']} 전표 {t['no']} 가 아님 — 그리드가 바뀐 듯, 멈춤")
        W.edit(sa, i, "cd_trade", "", t["code"])   # 편집칸이 빈칸일 때만 씀(공백 칸도 편집칸엔 빈칸으로 나옴)
        on_done(t)
    time.sleep(1)
    rows = W.show_period(sa, "0101", f"{last:04d}")
    bad = [t for t, i in zip(items, pos) if not (i < len(rows) and rows[i].get("da_date") == t["date"] and rows[i].get("no_acct") == t["no"]
                                                  and code10(rows[i].get("cd_trade")) == t["code"])]
    for t in items:
        log(f"  {t['date']} 전표 {t['no']} {t['acct']} {t['remark']} → {'확인' if t not in bad else '다름'}", secret=t["code"])
    if bad:
        raise W.Stop(f"재조회 다름 {len(bad)}줄 — 사람 확인")


def undo_all(sa, rows, items, last, log):
    """--undo: 금액으로 넣은 줄의 거래처 코드를 다시 빈칸으로(2026-12-08 한국대학봉사회 사용자 요청). 줄마다 지금 코드가 넣은 코드일 때만."""
    pos = []
    for t in items:
        hit = [i for i, r in enumerate(rows) if r.get("da_date") == t["date"] and r.get("no_acct") == t["no"] and r.get("cd_acctit") == t["acct"]
               and r.get("ty_gubn") == t["gubn"] and key(r.get("nm_remark")) == key(t["remark"]) and amt(r) == t["amt"]
               and code10(r.get("cd_trade")) == t["code"] and i not in pos]
        if len(hit) != 1:
            raise W.Stop(f"{t['date']} 전표 {t['no']} 맞는 줄 {len(hit)}개 — 멈춤")
        pos.append(hit[0])
    for t, i in zip(items, pos):
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus && g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); }}"); sa.wait_for_timeout(600)
        sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(600)
        v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null; }")
        if v is None or code10(v) != t["code"]:
            sa.evaluate("() => Grids.getActiveGrid().cancel()")
            raise W.Stop(f"{i}번 줄 편집칸 코드가 넣은 코드와 다름 — 안 지우고 멈춤")
        sa.evaluate("() => document.activeElement.select()")
        sa.keyboard.press("Backspace"); sa.wait_for_timeout(800)
        sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
        dl = [x.strip()[:60] for x in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
        if dl:
            raise W.Stop(f"창이 뜸 {dl} — 사람 확인")
    time.sleep(1)
    rows = W.show_period(sa, "0101", f"{last:04d}")
    bad = [t for t, i in zip(items, pos) if not (i < len(rows) and rows[i].get("da_date") == t["date"] and rows[i].get("no_acct") == t["no"] and blank(rows[i]))]
    for t in items:
        log(f"  {t['date']} 전표 {t['no']} {t['acct']} {t['remark']} → {'빈칸 확인' if t not in bad else '다름'}")
    if bad:
        raise W.Stop(f"재조회 빈칸 아님 {len(bad)}줄 — 사람 확인")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", help="명단(LIST)의 상호 일부, 하나만 맞아야 함")
    ap.add_argument("--year", type=int, default=datetime.date.today().year)
    ap.add_argument("--ref", help="적요 참고 달 예) 01-09 (기본 전체)")
    ap.add_argument("--target", help="고칠 달 예) 10-12 (기본 전체)")
    ap.add_argument("--apply", action="store_true", help="'적요' 줄 넣기")
    ap.add_argument("--amount", action="store_true", help="--apply 때 '금액' 줄도(사람 승인 뒤)")
    ap.add_argument("--accts", help="계정 이름만 예) 미수금,미지급금,선급금,선수금 (기본 ACCTS 전부)")
    ap.add_argument("--undo", help="plan_*.json — 그 파일의 '금액' 줄 코드를 다시 빈칸으로(넣은 코드일 때만)")
    ap.add_argument("--max", type=int, help="--undo 때 앞에서 N줄만(처음 시험용)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    W.FIRM = a.firm
    if a.accts:
        want = a.accts.split(",")
        miss = [n for n in want if n not in [v[0] for v in ACCTS.values()]]
        if miss:
            raise W.Stop(f"ACCTS 에 없는 계정 {miss}")
        for k in [k for k, v in ACCTS.items() if v[0] not in want]:
            del ACCTS[k]
    os.makedirs(OUT, exist_ok=True)
    stamp = f"{datetime.datetime.now():%m%d_%H%M}"
    logf = open(os.path.join(OUT, f"결과_{a.firm}_{a.year}_{stamp}.txt"), "w", encoding="utf-8")
    log = lambda s, secret="": (say(s), logf.write(s + (" " + str(secret) if secret else "") + "\n"), logf.flush())
    log(f"{a.firm} {a.year} 채권채무 거래처코드 — {'되돌리기' if a.undo else '넣기' + (' (+금액)' if a.amount else '') if a.apply else '점검(읽기만)'}")
    last = 1231 if a.year < datetime.date.today().year else int(f"{datetime.date.today():%m%d}")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        main_ = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(main_) != 1:
            raise W.Stop(f"위하고 메인 탭 {len(main_)}개")
        sales, post = wm.query_wehago(c, main_[0], W.biz_no(), a.firm)   # 새 탭으로 열고 닫음(약 20초)
        if not str(post.get("from_slip_date", "")).startswith(str(a.year)):
            raise W.Stop(f"매입매출장 조회 시작일 {post.get('from_slip_date')} — {a.year}년 아님")
        try:
            sa = W.open_slip(c)
        except W.Stop:   # 탭 글자를 읽는 순간 다른 탭에도 회사 이름이 잡히는 일이 있음(2026-12-07) — 한 번 더
            time.sleep(3); sa = W.open_slip(c)
        sa.bring_to_front()
        rows = W.show_period(sa, "0101", f"{last:04d}")   # 1년치 한 번(약 5천 줄, 10초)
        if not rows or str(rows[0].get("da_date", ""))[:4] != str(a.year):
            raise W.Stop("일반전표 조회 결과가 그 해가 아님 / 0줄")
        log(f"일반전표 {len(rows)}줄, 매입매출장 {len(sales)}줄")
        guessed = json.load(open(AMT_LOG, encoding="utf-8")) if os.path.exists(AMT_LOG) else []
        if a.undo:
            items = [o for o in json.load(open(a.undo, encoding="utf-8")) if o["상태"] in ("금액", "전표") and o["code"]][:a.max]
            log(f"되돌릴 줄 {len(items)}")
            undo_all(sa, rows, items, last, log)
            gone = {(o["date"], o["no"], o["acct"], o["remark"]) for o in items}
            json.dump([g for g in guessed if tuple(g) not in gone], open(AMT_LOG, "w", encoding="utf-8"), ensure_ascii=False)
            return log(f"끝 — {len(items)}줄 거래처 코드 빈칸으로, 재조회 확인")
        out, tests = plan(rows, sales, months(a.ref), months(a.target), guessed)
        sl = [p for p in SLIP if p in ACCTS and any(str(r.get("cd_acctit", "")).startswith(p) for r in rows)]
        if sl and not a.undo:   # 미수금·미지급금: 매입매출장 금액 대신 매입매출전표 분개(같은 계정·같은 금액)의 거래처
            tm = months(a.target)
            blank_o = [o for o in out if o["acct"][:3] in sl and o["상태"] in ("금액", "금액여럿", "없음")]
            T = [r for r in rows if str(r.get("cd_acctit", ""))[:3] in sl and not blank(r) and (tm is None or mon(r) in tm)]
            T = T[::max(1, len(T) // 100)][:100]   # shortcut: 정확도 시험은 100줄 표본(분개 읽기가 줄당 약 1초), 더 믿을 근거가 필요하면 늘림
            L_ = {p: [{"da_date": o["date"], "mn_bungae1": o["amt"]} for o in blank_o if o["acct"].startswith(p)] + [r for r in T if r["cd_acctit"].startswith(p)] for p in sl}
            mths = {p: ACCTS[p][1] for p in sl}
            upto = max(tm) if tm else int(f"{last:04d}"[:2])
            want = lambda s: any(str(s.get("ty_mth")) == mths[p] and slip_need(L_[p], [s]) for p in sl)
            slips, det, n = read_slips(sa, a.year, upto, want, a.firm)
            log(f"매입매출전표 {len(slips)}줄(1~{upto}월), 분개 새로 읽음 {n}")
            sa = W.open_slip(c)
            rows2 = W.show_period(sa, "0101", f"{last:04d}")
            if len(rows2) != len(rows):
                raise W.Stop(f"일반전표 다시 조회 {len(rows2)}줄 — 처음 {len(rows)}줄과 다름, 멈춤")
            rows = rows2
            for p in sl:
                sp = [s for s in slips if str(s.get("ty_mth")) == mths[p]]
                t = collections.Counter()
                for r in T:
                    if r["cd_acctit"].startswith(p):
                        cs = slip_cands(r, sp, det, p)
                        t["후보0" if not cs else "여럿" if len(cs) > 1 else "같음" if list(cs)[0][0] == code10(r["cd_trade"]) else "다름"] += 1
                ok = t["같음"] >= 0.7 * (t["같음"] + t["다름"]) if t["같음"] + t["다름"] >= 10 else True
                log(f"{ACCTS[p][0]}: 매입매출전표 분개 대조 시험(거래처 있는 줄 표본) {dict(t)}{'' if ok else ' — 70% 미만, 전표 후보 안 냄'}")
                for o in blank_o:
                    if o["acct"].startswith(p):
                        cs = slip_cands({"da_date": o["date"], "mn_bungae1": o["amt"]}, sp, det, p) if ok else set()
                        o["상태"] = "전표" if len(cs) == 1 else "전표여럿" if cs else "없음"
                        o["code"] = list(cs)[0][0] if len(cs) == 1 else None
                        o["후보"] = sorted([list(x) for x in cs], key=str)
        for pfx, t in tests.items():
            if not any(str(r.get("cd_acctit", "")).startswith(pfx) for r in rows):
                continue   # 이 회사에 없는 계정
            n = sum(1 for o in out if o["acct"].startswith(pfx))
            log(f"{ACCTS[pfx][0]}: 거래처 빈 줄 {n} — " + ", ".join(f"{k} {v}" for k, v in collections.Counter(o['상태'] for o in out if o['acct'].startswith(pfx)).items())
                + f" | 금액대조 시험(거래처 있는 줄) {dict(t)}")
        for o in out:
            log(f"  {o['date']} 전표 {o['no']} {o['acct']} 구분{o['gubn']} {o['remark']} {o['상태']} ({len(str(o['amt']))}자리)", secret=o["후보"])
        json.dump(out, open(os.path.join(OUT, f"plan_{a.firm}_{a.year}_{stamp}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        if not a.apply:
            log("→ 점검만. '적요' 줄은 --apply, '금액' 줄은 사람이 후보를 보고 승인하면 --apply --amount")
            return
        todo = [o for o in out if o["상태"] == "적요" or (a.amount and o["상태"] in ("금액", "전표"))]
        log(f"넣을 줄 {len(todo)}")

        def done(o):   # 금액 짐작으로 넣은 줄은 바로 기록 — 다음부터 적요 기준에서 뺌
            if o["상태"] in ("금액", "전표"):
                guessed.append([o["date"], o["no"], o["acct"], o["remark"]])
                json.dump(guessed, open(AMT_LOG, "w", encoding="utf-8"), ensure_ascii=False)
        if todo:
            apply_all(sa, rows, todo, last, log, done)
        log(f"끝 — {len(todo)}줄 넣고 재조회 확인. 남은 빈 줄 {len(out) - len(todo)}")


if __name__ == "__main__":
    try:
        main()
    except W.Stop as e:
        say(f"멈춤 — {e}"); sys.exit(1)
