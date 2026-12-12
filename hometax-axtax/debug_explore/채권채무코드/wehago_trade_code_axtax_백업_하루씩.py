# -*- coding: utf-8 -*-
"""명령: "채권채무코드" (2026-12-07 사용자 지정, 화면지도 섹션 34)
위하고 일반전표입력(SABK0102)의 채권·채무 계정 줄 중 거래처 코드가 빈 줄(공백만 든 칸 포함)에 거래처 코드를 건다.
  ① 적요 기준: 같은 계정에서 거래처가 붙은 줄 중 적요가 같은(NFKC·공백무시·대문자) 줄의 거래처가 딱 하나면 → '적요'
  ② 금액 참고: ①이 안 되면 매입매출장(SABK0116) 합계금액이 같은, 그날 이전 전표 거래처가 하나면 → '금액'(정확도 약 65%, 사람 승인 때만)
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
    print("selftest 통과")


# ---------- 위하고 ----------
def months(arg):
    if not arg:
        return None
    a, _, b = arg.partition("-")
    return set(range(int(a), int(b or a) + 1))


def apply_day(sa, items, log):
    """하루치 줄들을 모아 넣고 한 번 재조회로 확인. 줄을 다시 찾을 때 조건(전표·계정·적요·빈칸)에 맞는 줄이 딱 하나가 아니면 멈춤."""
    md = str(items[0]["date"])[4:]
    rows = W.show_period(sa, md, md)
    pos = []
    for t in items:
        hit = [i for i, r in enumerate(rows) if r.get("no_acct") == t["no"] and r.get("cd_acctit") == t["acct"] and r.get("ty_gubn") == t["gubn"]
               and key(r.get("nm_remark")) == key(t["remark"]) and blank(r) and amt(r) == t["amt"] and i not in pos]
        if len(hit) != 1:
            raise W.Stop(f"{t['date']} 전표 {t['no']} 맞는 줄 {len(hit)}개 — 멈춤")
        pos.append(hit[0])
    for t, i in zip(items, pos):
        W.edit(sa, i, "cd_trade", "", t["code"])   # 편집칸이 빈칸일 때만 씀(공백 칸도 편집칸엔 빈칸으로 나옴, 2026-12-07 확인)
    time.sleep(1)
    rows = W.show_period(sa, md, md)
    bad = [t for t, i in zip(items, pos) if code10(rows[i].get("cd_trade")) != t["code"]]
    for t in items:
        log(f"  {t['date']} 전표 {t['no']} {t['acct']} {t['remark']} → {'확인' if t not in bad else '다름'}", secret=t["code"])
    if bad:
        raise W.Stop(f"재조회 다름 {len(bad)}줄 — 사람 확인")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", help="명단(LIST)의 상호 일부, 하나만 맞아야 함")
    ap.add_argument("--year", type=int, default=datetime.date.today().year)
    ap.add_argument("--ref", help="적요 참고 달 예) 01-09 (기본 전체)")
    ap.add_argument("--target", help="고칠 달 예) 10-12 (기본 전체)")
    ap.add_argument("--apply", action="store_true", help="'적요' 줄 넣기")
    ap.add_argument("--amount", action="store_true", help="--apply 때 '금액' 줄도(사람 승인 뒤)")
    ap.add_argument("--accts", help="계정 이름만 예) 미수금,미지급금,선급금,선수금 (기본 ACCTS 전부)")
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
    log(f"{a.firm} {a.year} 채권채무 거래처코드 — {'넣기' + (' (+금액)' if a.amount else '') if a.apply else '점검(읽기만)'}")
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
        out, tests = plan(rows, sales, months(a.ref), months(a.target), guessed)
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
        todo = [o for o in out if o["상태"] == "적요" or (a.amount and o["상태"] == "금액")]
        days = collections.defaultdict(list)
        for o in todo:
            days[o["date"]].append(o)
        log(f"넣을 줄 {len(todo)} ({len(days)}일)")
        for d in sorted(days):
            apply_day(sa, days[d], log)
            guessed += [[o["date"], o["no"], o["acct"], o["remark"]] for o in days[d] if o["상태"] == "금액"]
            json.dump(guessed, open(AMT_LOG, "w", encoding="utf-8"), ensure_ascii=False)   # 줄 단위로 바로 기록
            time.sleep(2)
        log(f"끝 — {len(todo)}줄 넣고 재조회 확인. 남은 빈 줄 {len(out) - len(todo)}")


if __name__ == "__main__":
    try:
        main()
    except W.Stop as e:
        say(f"멈춤 — {e}"); sys.exit(1)
