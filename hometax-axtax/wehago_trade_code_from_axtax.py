# -*- coding: utf-8 -*-
"""전체 거래처(법인+개인) 일반전표 외상매출금·미수금·외상매입금·미지급금 거래처 빈 줄 코드 걸기 — 시작 날짜부터 (2026-12-24)
자료 = wehago_book_check_axtax.py --read 가 받은 debug_explore\\장부점검\\자료 (먼저 새로 받을 것). 한미식품·플레이모도 제외.
  이체제외 = 우리 회사 통장끼리 옮긴 줄(사용자 지정: 코드 안 검) — 같은 날 다른 통장에 같은 금액 반대 줄(그쪽도 거래처 빈칸), 적요가 우리 회사 이름, '국민목적으로' 꼴
  이름칸   = 거래처 이름은 적혀 있고 코드만 빈 줄, 그 이름의 코드가 하나
  상대줄   = 같은 전표 비용 줄 등에 거래처가 하나
  적요     = 같은 계정·같은 적요로 이미 처리된 거래처가 하나 (wehago_trade_code_axtax.plan)
  상호     = 적요가 그 회사 장부·매입매출장에 나온 거래처 이름과 맞고 코드가 하나
  그 밖은 넣지 않고 남은 줄. 사업소득·공단·세금·은행 거래처는 적요만으로 붙이지 않음(화면지도 34 2026-12-17).
사용: python -I wehago_trade_code_from_axtax.py --fresh [--rows 1-20]   10월 이후 전표가 있는 회사 일반전표 다시 읽기(읽기만)
      python -I wehago_trade_code_from_axtax.py [--from 20261001] [--rows 2,5]    계획(브라우저 안 씀) + 바탕화면 엑셀
      … --apply [--max 1] [--skip 번호:날짜:전표,…]   넣고 1년치 재조회(줄 안 바뀜 확인)      --selftest"""
import sys, os, re, json, argparse, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_book_check_axtax as B
import wehago_trade_code_axtax as T
import wehago_trade_code_inv_axtax as V

ACC = {"108": 1, "120": 1, "251": 2, "253": 2}
NOT = re.compile(r"은행|농협|새마을금고|신협|소득세|지방세|사업소득|근로소득|공단|세무서|구청|시청|카드")
MOVE = re.compile(r"^(국민|우리|하나|신한|기업|농협)?(은행|목적|통장|수익|예금)*(으로|에서)$|^(계좌|통장|자금|당행|타행)?(대체|이체)$|^예금\d+$")
V.OUTDIR = os.path.join(T.OUT, "전체빈줄")   # V.run·V.mark 가 여기 plan 파일을 씀
bankish = lambda r: str(r.get("cd_acctit"))[:3] in ("101", "102", "103", "104", "105")
debit = lambda r: str(r.get("ty_gubn")) in "135"


def moved(r, gl, by, firm):
    """우리 통장끼리 옮긴 줄이면 이유, 아니면 ''"""
    mine = [x for x in by[r["da_date"], r["no_acct"]] if bankish(x)]
    if not mine:
        return ""
    k, f = V.core(r.get("nm_remark")), V.core(firm)
    if len(k) >= 4 and (k == f or f.startswith(k)):
        return "적요가 우리 회사 이름"
    if MOVE.search(B.key(r.get("nm_remark"))):
        return "적요가 통장 이체"
    out = {T.code10(x.get("cd_trade")) for x in mine}
    a = {T.amt(r)} | {T.amt(x) for x in mine}
    for x in gl:   # 같은 날·다른 통장·같은 금액·반대 방향
        if x["da_date"] == r["da_date"] and x["no_acct"] != r["no_acct"] and all(bankish(y) or T.blank(y) for y in by[x["da_date"], x["no_acct"]]) and bankish(x) and T.amt(x) in a and debit(x) != debit(mine[0]) and T.code10(x.get("cd_trade")) not in out:
            return f"같은 날 다른 통장 같은 금액(전표 {x['no_acct']} {x.get('nm_remark') or ''})"
    return ""


def judge(gl, sales, firm, since, guessed=()):
    by = collections.defaultdict(list)
    for r in gl:
        by[r["da_date"], r["no_acct"]].append(r)
    skip = {T.code10(r["cd_trade"]) for r in gl if bankish(r) and not T.blank(r)}
    ok = lambda c, n: c not in skip and str(n or "").strip() and not NOT.search(str(n)) and V.core(firm) not in V.core(n)
    book, side = {}, {1: {}, 2: {}}   # 장부 전체 / 매출쪽·매입쪽 거래처
    for r in gl:
        if not T.blank(r) and ok(T.code10(r["cd_trade"]), r.get("nm_trade")):
            book[T.code10(r["cd_trade"])] = r["nm_trade"]
            if str(r["cd_acctit"])[:3] in ACC:
                side[ACC[str(r["cd_acctit"])[:3]]][T.code10(r["cd_trade"])] = r["nm_trade"]
    for s in sales or []:
        if s.get("ty_col") is None and str(s.get("cd_trade") or "").strip() and str(s.get("ty_mth")) in "12" and ok(T.code10(s["cd_trade"]), s.get("nm_trade")):
            c = T.code10(s["cd_trade"]); book[c] = s["nm_trade"]
            side[int(s["ty_mth"])][c] = s["nm_trade"]
    out = []
    for o in T.plan(gl, sales or [], guessed=guessed)[0]:
        if o["acct"][:3] not in ACC or str(o["date"]) < since:
            continue
        prev, cand = (o["상태"], o["code"]), o["후보"]
        slip = by[o["date"], o["no"]]
        r = next(x for x in slip if x["cd_acctit"] == o["acct"] and T.blank(x) and T.amt(x) == o["amt"] and x.get("nm_remark") == o["remark"] and x.get("ty_gubn") == o["gubn"])
        opp = {T.code10(x["cd_trade"]): x["nm_trade"] for x in slip if x is not r and not bankish(x) and not T.blank(x)}
        S = side[ACC[o["acct"][:3]]]
        hit = V.name_hit(o["remark"], S) or V.name_hit(o["remark"], book)
        o["code"], o["이름"] = None, ""
        own = {c for c, n in book.items() if B.key(r.get("nm_trade")) and V.core(n) == V.core(r.get("nm_trade"))}   # 이름만 있고 코드가 빈 줄
        why = moved(r, gl, by, firm)
        if why:
            o["상태"], o["근거"], o["후보"] = "이체제외", why, []
        elif len(own) == 1:
            c = next(iter(own)); o["상태"], o["code"], o["이름"], o["근거"] = "이름칸", c, book[c], "거래처 이름은 있고 코드만 빈 줄"
        elif len(opp) == 1 and all(ok(*x) for x in opp.items()):
            (o["code"], o["이름"]), = opp.items(); o["상태"], o["근거"] = "상대줄", "같은 전표 상대 줄 거래처"
        elif prev[0] == "적요" and "차입금" not in str(o["remark"]) and ok(prev[1], cand[0][1]):
            if hit and prev[1] not in hit:
                o["상태"], o["근거"], o["후보"] = "엇갈림", "적요 전례와 상호가 다름", cand + [[c, book[c]] for c in sorted(hit)]
            else:
                o["상태"], o["code"], o["이름"], o["근거"] = "적요", prev[1], cand[0][1], "같은 계정·같은 적요 전례"
        elif prev[0] == "적요" and "차입금" not in str(o["remark"]):
            o["상태"], o["근거"] = "확인", "전례가 사업소득·세금·은행 거래처 — 적요만으로 안 붙임"
        elif prev[0] == "일반적요" or "차입금" in str(o["remark"]):
            o["상태"], o["근거"] = "일반적요", "일반 적요(차입금 등) — 누구인지 모름"
        elif len(hit) == 1:
            c = next(iter(hit)); o["상태"], o["code"], o["이름"], o["근거"] = "상호", c, book[c], "장부·매입매출장 거래처 이름 일치"
        elif len(own) > 1:
            o["상태"], o["근거"], o["후보"] = "후보여럿", "거래처 이름은 있는데 그 이름의 코드가 여럿", [[c, book[c]] for c in sorted(own)]
        elif hit:
            o["상태"], o["근거"], o["후보"] = "후보여럿", "이름이 맞는 거래처 코드 여럿", [[c, book[c]] for c in sorted(hit)]
        else:
            o["근거"] = {"금액": "금액만 같은 매입매출", "금액여럿": "금액 같은 거래처 여럿"}.get(prev[0], "거래처를 못 찾음")
        out.append(o)
    n = collections.Counter((o["date"], o["no"], o["acct"], o["gubn"], B.key(o["remark"]), o["amt"]) for o in out)
    for o in out:
        if o["code"] and n[o["date"], o["no"], o["acct"], o["gubn"], B.key(o["remark"]), o["amt"]] > 1:
            o["후보"], o["code"], o["상태"], o["근거"] = [[o["code"], o["이름"]]], None, "같은줄둘", "한 전표에 똑같은 줄이 둘 이상"
    return out


def fresh(since, rows):
    """--since 뒤 전표가 있던 회사만 일반전표를 다시 읽어 OUTDIR\\gl_번호.json (회사당 약 20초). 오늘 받은 것은 건너뜀. 매입매출장은 장부점검 자료 그대로."""
    import time, datetime
    from playwright.sync_api import sync_playwright
    import axtax_common as cm, wehago_research_salary_axtax as W
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        home = cm.wehago_main(ctx)
        if cm.is_login(home):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        for no, sfx, name, biz, f in B.entries(B.load_targets(rows)):
            if not f or any(x in name for x in B.EXCLUDE + B.DUP_ONLY):
                continue
            d = json.load(open(f, encoding="utf-8")); g = os.path.join(V.OUTDIR, f"gl_{no:03d}{sfx}.json")
            if d["gisu"][1] < since or not any(str(r["da_date"]) >= since for r in d["gl"]):
                continue
            if os.path.exists(g) and datetime.date.fromtimestamp(os.path.getmtime(g)) == B.TODAY:
                continue
            t0 = time.time()
            try:
                with B.open_sa(ctx, home, biz, name, int(sfx[1:]) - 1 if sfx else None) as sa:
                    closes = lambda: [(b.click(), sa.wait_for_timeout(500)) for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all()]
                    closes()
                    norm = lambda t: re.sub(r"\(주\)|주식회사|[()㈜\s]", "", B.key(t))
                    nm, h = norm(name), norm(sa.locator("body").inner_text()[:3000])
                    if not any(nm[i:i + 3] in h for i in range(max(1, len(nm) - 2))):
                        raise cm.Fail("SmartA 탭이 다른 회사")
                    sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1500)
                    sa.locator("a#SABK0102").filter(visible=True).first.click(timeout=10000); sa.wait_for_timeout(5000); closes()
                    gl = [r for r in W.show_period(sa, d["gisu"][0][4:], f"{B.TODAY:%m%d}") if r.get("da_date")]
                    d["gl"] = [r for r in d["gl"] if r.get("da_date")]   # 합계 줄은 빼고 비교
                    if not gl or not d["gisu"][0] <= str(gl[0]["da_date"]) <= d["gisu"][1] or len(gl) < 0.9 * len(d["gl"]):
                        raise cm.Fail(f"일반전표가 이 기수·이 회사가 아닌 듯 ({len(gl)}줄, 전에 {len(d['gl'])}줄)")
                json.dump(gl, open(g, "w", encoding="utf-8"), ensure_ascii=False, default=str)
                print(f"{no}{sfx}: {len(gl)}줄 (전 {len(d['gl'])}) {time.time() - t0:.0f}초", flush=True)
            except Exception as e:
                print(f"{no}{sfx}: 실패 — {type(e).__name__} {str(e)[:120]}", flush=True)
            cm.rest(2, 3)


def registered(tag):
    """trade_master.py 가 읽어 둔 거래처등록 {코드10: 상호}. 없으면 빈 것(→ --put 은 후보만 됨)"""
    f = os.path.join(T.OUT, f"거래처등록_{tag}.json")
    return {T.code10(r["cd_trade"]): r["nm_trade"] for r in json.load(open(f, encoding="utf-8"))} if os.path.exists(f) else {}


def selftest():
    def R(d, no, a, g, rem, c="", n="", m=100):
        return {"da_date": d, "no_acct": no, "cd_acctit": a, "ty_gubn": g, "nm_remark": rem, "cd_trade": c, "nm_trade": n, "mn_bungae2": m}
    A, Z = ("0000098001", "국민(1)"), ("0000098002", "우리(2)")
    gl = [R(20261001, 1, "25300", "3", "무엇"), R(20261001, 1, "10300", "4", "무엇", *A), R(20261001, 2, "10300", "3", "입금", *Z), R(20261001, 2, "10800", "4", "입금"), R(20261005, 1, "10800", "4", "가나다상사", "0000000007", "가나다상사"),
          R(20261002, 1, "25300", "4", "커피", m=5), R(20261002, 1, "81100", "3", "커피", "0000000008", "커피집", 5),
          R(20261003, 1, "10800", "4", "국민가나다상사", m=9), R(20261003, 1, "10300", "3", "x", *A, 9),
          R(20261004, 1, "25300", "3", "국민목적으로", m=8), R(20261004, 1, "10300", "4", "x", *A, 8), R(20260930, 1, "25300", "3", "옛날", m=3), R(20261006, 1, "25300", "3", "메모", "", "가나다상사", 4)]
    g = judge(gl, [], "주식회사 테스트회사", "20261001")
    got = {(o["date"], o["상태"], o["code"]) for o in g}
    assert got == {(20261001, "이체제외", None), (20261006, "이름칸", "0000000007"), (20261002, "상대줄", "0000000008"), (20261003, "상호", "0000000007"), (20261004, "이체제외", None)}, got
    assert registered("없는회사") == {}
    two = [R(20261001, 1, "81500", "3", "x", "0000000001", "(주)예스코"), R(20261001, 2, "81500", "3", "y", "0000000002", "주식회사 예스코"), R(20261002, 1, "25300", "3", "메모", "", "(주)예스코")]
    o, = judge(two, [], "주식회사 테스트회사", "20261001")
    assert (o["상태"], o["code"], [c for c, _ in o["후보"]]) == ("후보여럿", None, ["0000000001", "0000000002"]), o
    print("selftest 통과")


def excel(L, since):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    H = ["번호", "상호", "날짜", "전표", "계정", "차대", "적요", "금액", "판정", "근거", "코드", "거래처", "후보(넣지 않음)", "결과"]
    S = {"코드 넣은 줄": [], "넣을 줄(아직)": [], "통장 이체 제외": [], "남은 줄": []}
    for no, sfx, name, o in L:
        t = "코드 넣은 줄" if o.get("결과") else "넣을 줄(아직)" if o["code"] else "통장 이체 제외" if o["상태"] == "이체제외" else "남은 줄"
        S[t].append([f"{no}{sfx}", name, str(o["date"]), o["no"], T.ACCTS[o["acct"][:3]][0], "차변" if str(o["gubn"]) in "135" else "대변", o["remark"], o["amt"],
                     o["상태"], o["근거"], o["code"], o["이름"], ", ".join(f"{c} {n}" for c, n in o["후보"][:5]) if not o["code"] else "", o.get("결과")])
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    for t, rows in S.items():
        ws = wb.create_sheet(t); ws.append(H)
        for r in rows:
            ws.append(r)
        for c, w in zip(ws[1], (7, 24, 10, 7, 11, 6, 30, 14, 10, 34, 12, 24, 40, 18)):
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7"); ws.column_dimensions[c.column_letter].width = w
        for c in ws["H"][1:]:
            c.number_format = "#,##0"
        ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
    path = os.path.join(os.path.expanduser("~"), "Desktop", f"거래처코드_빈줄_{since}부터_{B.TODAY:%Y%m%d}.xlsx")
    wb.save(path)
    assert [w.max_row - 1 for w in openpyxl.load_workbook(path)] == [len(x) for x in S.values()], "저장본 줄 수 다름"
    print({t: len(x) for t, x in S.items()}, "→", path, "(다시 열어 확인)")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="since", default="20261001"); ap.add_argument("--rows"); ap.add_argument("--fresh", action="store_true", help="그 회사들 일반전표만 다시 읽기"); ap.add_argument("--apply", action="store_true")
    ap.add_argument("--max", type=int); ap.add_argument("--skip", default="", help="번호:날짜:전표,… 넣지 않을 줄"); ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--put", default="", help="번호:날짜:전표:코드,… 사람이 고른 줄(후보나 거래처등록에 있는 코드만), 이 줄들만 넣음")
    a = ap.parse_args()
    put = {x.rsplit(":", 1)[0]: x.rsplit(":", 1)[1].zfill(10) for x in a.put.split(",") if x}; done = []
    if a.selftest:
        return selftest()
    os.makedirs(V.OUTDIR, exist_ok=True)
    if a.fresh:
        fresh(a.since, B.parse_rows(a.rows))
    guessed = json.load(open(T.AMT_LOG, encoding="utf-8")) if os.path.exists(T.AMT_LOG) else []
    skip = set(a.skip.split(",")); tot = collections.Counter(); todo, files = [], []
    for no, sfx, name, biz, f in B.entries(B.load_targets(B.parse_rows(a.rows))):
        if not f or any(x in name for x in B.EXCLUDE + B.DUP_ONLY):
            continue
        d = json.load(open(f, encoding="utf-8"))
        if d["gisu"][1] < a.since:
            continue
        g = os.path.join(V.OUTDIR, f"gl_{no:03d}{sfx}.json")
        if os.path.exists(g) and os.path.getmtime(g) > os.path.getmtime(f):
            d["gl"] = json.load(open(g, encoding="utf-8"))
        out = judge(d["gl"], d["sales"], name, a.since, guessed)
        for o in out:
            if o["code"] and f"{no}{sfx}:{o['date']}:{o['no']}" in skip:
                o["후보"], o["code"], o["상태"], o["근거"] = [[o["code"], o["이름"]]], None, "확인", "눈으로 보고 뺌"
        for key, c in put.items():
            hit = [o for o in out if f"{no}{sfx}:{o['date']}:{o['no']}" == key]
            if key.split(":")[0] == f"{no}{sfx}":
                names = {**registered(f"{no:03d}{sfx}"), **(dict(hit[0]["후보"]) if hit else {})}
                if len(hit) != 1 or c not in names:
                    raise SystemExit(f"{key}: 빈 줄 {len(hit)}개거나 후보·거래처등록에 없는 코드 — 멈춤")
                hit[0].update(code=c, 이름=names[c], 상태="사람지정", 근거="지정한 코드(--put)"); done.append(key)
        pf = os.path.join(V.OUTDIR, f"plan_{no:03d}{sfx}.json")   # 이미 넣은 줄은 결과를 이어받음
        k = lambda o: (o["date"], o["no"], o["acct"], o["gubn"], o["remark"], o["amt"])
        old = {k(o): o for o in json.load(open(pf, encoding="utf-8")) if o.get("결과")} if os.path.exists(pf) else {}
        out = [old.pop(k(o), o) for o in out] + list(old.values())
        json.dump(out, open(pf, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        c = collections.Counter(o["상태"] for o in out); tot += c
        if out:
            print(f"{no}{sfx}: 빈 줄 {len(out)} — {dict(c)}"); files.append((no, sfx, name, pf))
        items = [o for o in out if o["code"] and not o.get("결과") and (not put or o["상태"] == "사람지정")]
        if items:
            todo.append((no, sfx, name, biz, d, items[:a.max]))
    print("합계", dict(tot))
    if len(done) != len(put):
        raise SystemExit(f"--put 중 못 찾은 줄: {set(put) - set(done)}")
    if a.apply:
        V.run(todo)
    excel([(no, sfx, name, o) for no, sfx, name, pf in files for o in json.load(open(pf, encoding="utf-8"))], a.since)


if __name__ == "__main__":
    main()
