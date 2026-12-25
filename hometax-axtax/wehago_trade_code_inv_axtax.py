# -*- coding: utf-8 -*-
"""법인 기장: 일반전표 외상매출금·미수금·선수금·가지급금·외상매입금·미지급금 거래처 빈 줄을 세금계산서·계산서 거래처와 대조 (2026-12-23)
자료 = wehago_book_check_axtax.py --read 가 받은 debug_explore\\장부점검\\자료 (먼저 새로 받을 것).
  확실 = 적요에 그 해 세금계산서·계산서 거래처 상호가 들어 있고(매출 계정↔매출, 매입 계정↔매입) 맞는 코드가 하나
  적요 = 같은 적요로 이미 처리된 거래처가 하나이고 그 거래처의 계산서가 있음 (wehago_trade_code_axtax.plan)
  그 밖(금액만 같음·후보 여럿·계산서 없음)은 넣지 않고 남은줄로 — 사람 확인
사용: python -I wehago_trade_code_inv_axtax.py [--rows 2,5]           계획 엑셀(브라우저 안 씀)
      python -I wehago_trade_code_inv_axtax.py --rows 2 --apply [--max 1]  확실·적요 줄 넣고 재조회
      python -I wehago_trade_code_inv_axtax.py --excel   바탕화면 엑셀(중복 후보·넣은 줄·남은 줄)
      --selftest
한미식품(70)·플레이모도 제외."""
import sys, os, re, json, argparse, datetime, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import axtax_common as cm
import wehago_book_check_axtax as B
import wehago_trade_code_axtax as T

SIDE = {"108": 1, "120": 1, "259": 1, "251": 2, "253": 2, "134": 0}   # 1매출 2매입 0계산서와 무관
for _k in [k for k in T.ACCTS if k not in SIDE]:
    del T.ACCTS[_k]
BANK = re.compile(r"^(국민|신한|우리|하나|기업|농협|신협|카뱅|토스|케이|금고|부산|새마을|수협|우체국|유페이)")
OUTDIR = os.path.join(T.OUT, "계산서대조")


def core(s):
    s = re.sub(r"주식회사|유한회사|농업회사법인|\((주|유|재|사)\)", "", B.key(s))
    return re.sub(r"[^0-9A-Z가-힣]", "", s.replace("SK", "에스케이"))


def name_hit(remark, partners):
    """partners={코드: 이름} → 적요에 든 거래처 코드들. 긴 이름이 우선, 은행 접두어는 떼고도 본다."""
    full = core(re.split(r"\*\*", str(remark or ""))[0].rstrip("("))   # '상호**용도 현장' — ** 뒤는 메모라 안 봄
    rs = {full, BANK.sub("", full)}
    hit = {}
    for c, nm in partners.items():
        p = core(nm)
        if len(p) < 3 or p.isdigit():
            continue
        for r in rs:
            # 3글자는 사람 이름일 수 있어 통째 같을 때만, 4글자부터 포함·잘린 상호(앞부분 4글자 이상) 인정
            if r == p or (len(p) >= 4 and p in r) or (len(r) >= 4 and p.startswith(r)):
                hit[c] = len(p) if p in r else len(r)
    m = max(hit.values(), default=0)
    return {c for c, n in hit.items() if n == m}


def judge(gl, sales, guessed=()):
    part = {1: {}, 2: {}}; amts = collections.defaultdict(set)
    for s in sales or []:
        if s.get("ty_col") is None and s.get("ty_mth2") in B.TAXINV and str(s.get("cd_trade") or "").strip():
            m, c = int(s["ty_mth"]), T.code10(s["cd_trade"])
            part[m][c] = s.get("nm_trade"); amts[m, c].add(int(s.get("mn_sum") or 0))
    out, _ = T.plan(gl, sales or [], guessed=guessed)
    for o in out:
        side = SIDE[o["acct"][:3]]; P = part.get(side, {}); prev = (o["상태"], o["code"], o["후보"])
        o["code"], o["이름"], o["근거"] = None, "", ""
        hit = name_hit(o["remark"], P) if side and prev[0] != "일반적요" else set()
        if len(hit) == 1:
            c = next(iter(hit))
            if prev[0] == "적요" and prev[1] != c:
                o["상태"], o["후보"] = "엇갈림", [[c, P[c]]] + prev[2]
                o["근거"] = "적요 전례와 계산서 상호가 서로 다름"
            else:
                o["상태"], o["code"], o["이름"] = "확실", c, P[c]
                o["근거"] = "계산서 상호 일치" + (" + 같은 금액 계산서" if o["amt"] in amts[side, c] else "")
        elif len(hit) > 1:
            o["상태"], o["후보"], o["근거"] = "후보여럿", [[c, P[c]] for c in sorted(hit)], "상호가 같은 거래처 코드 여럿"
        elif prev[0] == "적요" and prev[1] in P:
            o["code"], o["이름"], o["근거"] = prev[1], P[prev[1]], "같은 적요 전례 + 그 거래처 계산서 있음"
        elif prev[0] == "적요":
            o["상태"], o["근거"] = "계산서없음", "같은 적요 전례는 있으나 그 거래처 계산서 없음"
        else:
            o["근거"] = {"금액": "금액만 같은 계산서", "금액여럿": "금액 같은 거래처 여럿"}.get(prev[0], "맞는 계산서 못 찾음")
    seen = collections.Counter((o["date"], o["no"], o["acct"], o["gubn"], B.key(o["remark"]), o["amt"]) for o in out)
    for o in out:   # 똑같은 줄이 한 전표에 둘 — 어느 줄인지 못 가림
        if o["code"] and seen[o["date"], o["no"], o["acct"], o["gubn"], B.key(o["remark"]), o["amt"]] > 1:
            o["상태"], o["후보"], o["code"], o["근거"] = "같은줄둘", [[o["code"], o["이름"]]], None, "한 전표에 똑같은 줄이 둘 이상"
    return out


def selftest():
    P = {"1": "(주)은성유통", "2": "김기수", "3": "주식회사 일산점원마트", "4": "은성"}
    assert name_hit("봉두기(은성유통)", P) == {"1"} and name_hit("국민김기수", P) == {"2"}
    assert name_hit("주식회사일산점원마", P) == {"3"} and name_hit("김기수산", P) == set() and name_hit("운임", P) == set()
    assert name_hit("기업(주)만남퀵화**운송 은성유통", {"1": "은성유통", "5": "주식회사 만남퀵화물"}) == {"5"}
    R = lambda d, a, rem, c="", m=100: {"da_date": d, "no_acct": 1, "cd_acctit": a, "nm_remark": rem, "cd_trade": c, "mn_bungae2": m, "ty_gubn": "4"}
    S = [{"ty_col": None, "ty_mth": 1, "ty_mth2": 11, "cd_trade": "000001", "nm_trade": "은성유통", "mn_sum": 100, "da_date": "20260101"},
         {"ty_col": None, "ty_mth": 1, "ty_mth2": 17, "cd_trade": "000009", "nm_trade": "카드손님", "mn_sum": 5, "da_date": "20260101"}]
    g = judge([R(20260201, "10800", "은성유통"), R(20260202, "25300", "은성유통", m=7), R(20260203, "10800", "카드손님", m=8)], S)
    assert [o["상태"] for o in g] == ["확실", "없음", "없음"], g   # 매입 계정엔 매출 계산서 안 씀, 카드 매출은 계산서 아님
    print("selftest 통과")


def targets(rows):
    for no, sfx, name, biz, f in B.entries(B.load_targets(rows)):
        if B.corp(biz) and f and not any(x in name for x in B.EXCLUDE + B.DUP_ONLY):
            yield no, sfx, name, biz, f


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--excel", action="store_true"); ap.add_argument("--rows"); ap.add_argument("--apply", action="store_true"); ap.add_argument("--max", type=int); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if a.excel:
        return excel(B.parse_rows(a.rows))
    os.makedirs(OUTDIR, exist_ok=True)
    guessed = json.load(open(T.AMT_LOG, encoding="utf-8")) if os.path.exists(T.AMT_LOG) else []
    tot = collections.Counter(); todo = []
    for no, sfx, name, biz, f in targets(B.parse_rows(a.rows)):
        d = json.load(open(f, encoding="utf-8"))
        if d["gisu"][1] < f"{B.TODAY:%Y}0101":
            print(f"{no}{sfx}: 올해 기수 없음 — 건너뜀"); continue
        out = judge(d["gl"], d["sales"], guessed)
        pf = os.path.join(OUTDIR, f"plan_{no:03d}{sfx}.json")   # 이미 넣은 줄은 결과를 이어받고 다시 안 넣음
        k = lambda o: (o["date"], o["no"], o["acct"], o["gubn"], o["remark"], o["amt"])
        old = {k(o): o for o in json.load(open(pf, encoding="utf-8")) if o.get("결과")} if os.path.exists(pf) else {}
        out = [old.pop(k(o), o) for o in out] + list(old.values())
        json.dump(out, open(pf, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        c = collections.Counter(o["상태"] for o in out); tot += c
        if out:
            print(f"{no}{sfx}: 빈 줄 {len(out)} — {dict(c)}")
        items = [o for o in out if o["code"] and not o.get("결과")]
        if items:
            todo.append((no, sfx, name, biz, d, items[:a.max]))
    print("합계", dict(tot))
    if a.apply:
        run(todo)


def mark(no, sfx, items, text):
    """plan 파일의 그 줄에 '결과' 를 적는다 — --excel 이 읽음."""
    f = os.path.join(OUTDIR, f"plan_{no:03d}{sfx}.json")
    P = json.load(open(f, encoding="utf-8"))
    k = lambda o: (o["date"], o["no"], o["acct"], o["gubn"], o["remark"], o["amt"])
    ks = {k(o) for o in items}
    for o in P:
        if k(o) in ks:
            o["결과"] = text
    json.dump(P, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def excel(rows):
    """바탕화면 법인기장_중복·거래처코드_날짜.xlsx — 중복 후보(한미 포함) + 코드 넣은 줄 + 남은 줄. 저장 뒤 다시 열어 줄 수 대조."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    dup, put, left = [], [], []
    for no, sfx, name, biz, f in B.entries(B.load_targets(rows)):
        if not B.corp(biz) or not f or any(x in name for x in B.EXCLUDE):
            continue
        d = json.load(open(f, encoding="utf-8"))
        if d["gisu"][1] < f"{B.TODAY:%Y}0101":
            continue
        for kind, r, why in [h for h in B.check_gl(d["gl"], dup_only=True) if h[0] == "중복"] + B.check_sales(d["sales"], no):
            sale = kind != "중복"
            dup.append([no, name, "매입매출전표" if sale else "일반전표", str(r["da_date"]), r["no_acct"], r.get("nm_mth2") if sale else "", r.get("nm_acctit"),
                        r.get("nm_trade"), r.get("nm_good") if sale else r.get("nm_remark"), int(r.get("mn_sum") or 0) if sale else B.amt(r), why])
        pf = os.path.join(OUTDIR, f"plan_{no:03d}{sfx}.json")
        for o in json.load(open(pf, encoding="utf-8")) if os.path.exists(pf) and not any(x in name for x in B.DUP_ONLY) else []:
            cand = ", ".join(f"{c} {n}" for c, n in o["후보"][:5])
            row = [no, name, str(o["date"]), o["no"], T.ACCTS[o["acct"][:3]][0], "차변" if str(o["gubn"]) in "135" else "대변", o["remark"], o["amt"]]
            (put if o.get("결과") else left).append(row + ([o["code"], o["이름"], o["근거"], o["결과"]] if o.get("결과") else [o["상태"], o["근거"], cand]))
    base = ["번호", "상호", "날짜", "전표", "계정", "차대", "적요", "금액"]
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    for t, H, L in (("중복 후보", ["번호", "상호", "화면", "날짜", "전표", "유형", "계정", "거래처", "품명·적요", "금액", "사유"], dup),
                    ("코드 넣은 줄", base + ["코드", "거래처", "근거", "결과"], put), ("남은 줄", base + ["판정", "이유", "후보(넣지 않음)"], left)):
        ws = wb.create_sheet(t); ws.append(H)
        for x in L:
            ws.append(x)
        for i, c in enumerate(ws[1]):
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
            ws.column_dimensions[c.column_letter].width = {"상호": 24, "품명·적요": 30, "적요": 30, "거래처": 26, "사유": 44, "근거": 32, "이유": 32, "후보(넣지 않음)": 44, "금액": 14}.get(H[i], 11)
            if H[i] == "금액":
                for y in ws[c.column_letter][1:]:
                    y.number_format = "#,##0"
        ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
    path = os.path.join(os.path.expanduser("~"), "Desktop", f"법인기장_중복·거래처코드_{B.TODAY:%Y%m%d}.xlsx")
    wb.save(path)
    chk = openpyxl.load_workbook(path)
    assert [w.max_row - 1 for w in chk] == [len(dup), len(put), len(left)], "저장본 줄 수 다름"
    print(f"중복 후보 {len(dup)}줄 · 넣은 줄 {len(put)} · 남은 줄 {len(left)} → {path} (다시 열어 확인)")


def run(todo):
    from playwright.sync_api import sync_playwright, Error as PWError
    import wehago_research_salary_axtax as W
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        home = cm.wehago_main(ctx)
        if cm.is_login(home):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        for no, sfx, name, biz, d, items in todo:
            logf = open(os.path.join(OUTDIR, f"결과_{no:03d}{sfx}_{datetime.datetime.now():%m%d_%H%M%S}.txt"), "w", encoding="utf-8")
            log = lambda s, secret="": (logf.write(f"{s} {secret}\n"), logf.flush())
            n = []
            try:
                with B.open_sa(ctx, home, biz, name, int(sfx[1:]) - 1 if sfx else None) as sa:
                    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
                        b.click(); sa.wait_for_timeout(500)
                    norm = lambda t: re.sub(r"\(주\)|주식회사|[()㈜\s]", "", B.key(t))
                    nm, h = norm(name), norm(sa.locator("body").inner_text()[:3000])
                    if not any(nm[i:i + 3] in h for i in range(max(1, len(nm) - 2))):
                        raise cm.Fail("SmartA 탭이 다른 회사")
                    sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1500)
                    sa.locator("a#SABK0102").filter(visible=True).first.click(timeout=10000); sa.wait_for_timeout(6000)
                    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
                        b.click(); sa.wait_for_timeout(500)
                    if "SABK0102" not in sa.url:
                        raise cm.Fail("일반전표입력으로 못 옮김")
                    if d["gisu"][0][4:] != "0101":
                        raise cm.Fail("기수가 1월 시작이 아님 — 손으로")   # apply_all 이 0101 부터 재조회
                    last = int(f"{B.TODAY:%m%d}")
                    rows = W.show_period(sa, "0101", f"{last:04d}")
                    if not rows or not d["gisu"][0] <= str(rows[0].get("da_date", "")) <= d["gisu"][1]:
                        raise cm.Fail("일반전표 조회가 이 기수가 아님")
                    T.apply_all(sa, rows, items, last, log, lambda o: (n.append(o), log(f"넣음 {o['date']} {o['no']}")))
                    after = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")   # apply_all 끝의 재조회 결과
                    sig = lambda L: collections.Counter((r["da_date"], r["no_acct"], r["cd_acctit"], str(r.get("ty_gubn")), B.key(r.get("nm_remark")), T.amt(r)) for r in L if r.get("da_date"))
                    if sig(after) != sig(rows):   # 거래처 칸 말고는 아무것도 안 바뀌어야 함 — 줄 삭제 금지(사용자 지정 2026-12-23)
                        raise SystemExit(f"{no}{sfx}: 넣기 전후 전표 줄이 다름 — 전체 멈춤, 사람 확인")
                mark(no, sfx, items, "넣음·재조회 확인")
                print(f"{no}{sfx}: {len(items)}줄 넣고 재조회 확인", flush=True)
            except (cm.Fail, W.Stop, B.Many, PWError) as e:
                mark(no, sfx, n, "넣음·재조회 못 함 — 확인 필요")
                print(f"{no}{sfx}: 멈춤 — {e} (쓴 줄 {len(n)}/{len(items)})", flush=True)
            finally:
                logf.close()


if __name__ == "__main__":
    main()
