"""접대비 적요코드 — 카드 사용분 01, 경조사비 10 (일반전표입력 적요 앞 Code 칸, 화면지도 섹션 72)
  (인자 없음)   미리보기 엑셀(바탕화면) — 저장해 둔 장부 자료로 판정, 위하고 안 씀
  --apply --rows 32 --sheet 미리보기.xlsx [--max 1] [--solo 02]  ★쓰기(승인 뒤, 회사 하나씩): 판정 '표시' 줄번호·코드만 → 재조회 대조
                 --solo 02 = 개인사업자 카드 줄은 02(신용카드(개인))로
                 확인필요 줄은 판정 '표시'·이유 '사용자 지정'으로 적은 엑셀만(카드면 01, 그 외 10)
  --selftest
"""
import argparse, contextlib, datetime, glob, json, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm
import wehago_except3_axtax as X

BOOK = os.path.join(os.path.dirname(X.DATA), "장부점검", "자료")
EVENT = re.compile(r"부의|조의|축의|경조|근조|결혼|개업|(부친|모친|장인|장모|빙부|빙모|조부|조모|본인|부인|형님|삼촌)상")
FLOWER = re.compile(r"꽃|화환|플라워|플로라|플로랑|화원|난원|농원")
STD = {"01": re.compile(r"신용카드\(법인\)|해외접대비"), "02": re.compile(r"신용카드\(개인\)"), "10": re.compile("경조사비 지급")}


def judge(r):
    """(판정, 코드, 이유)"""
    s, kind = f"{r.get('nm_trade') or ''} {r.get('nm_remark') or ''}", str(r.get("no_exter2"))
    if kind == "89":
        return "확인필요", "", "현금영수증 — 카드도 경조사비도 아님"
    if kind == "88":
        if FLOWER.search(s):
            return "표시", "01", "카드로 산 꽃·화환(전년도도 01)"
        if EVENT.search(str(r.get("nm_remark") or "")) and "경조사비 지급" not in str(r.get("nm_remark")) or re.search(r"(결혼|개업|[친인모부]상)$", str(r.get("nm_trade") or "").strip()):
            return "확인필요", "", "카드 줄인데 경조사 이름"
        return "표시", "01", "카드 사용분"
    return ("표시", "10", "경조사비") if EVENT.search(s) else ("확인필요", "", "카드도 경조사비도 아님")


def pick(L):
    return [r for r in L if r.get("da_date") and X.debit(r) and X.ENT.search(str(r.get("nm_acctit"))) and str(r["da_date"]).startswith(str(X.Y)) and not str(r.get("cd_remark") or "").strip()]


def files(no):
    c = sorted(glob.glob(os.path.join(X.DATA, f"카드전_{no:03d}_2*.json")))
    return c[-1:] or sorted(glob.glob(os.path.join(BOOK, f"{no:03d}.json")) + glob.glob(os.path.join(BOOK, f"{no:03d}-*.json")))


def lost(r):
    """코드를 넣으면 표준 문구로 바뀌어 없어지는 내용 — 거래처 칸에 안 남는 적요인가"""
    n = lambda t: re.sub(r"[\W_]", "", str(t or ""))
    return bool(n(r["nm_remark"])) and n(r["nm_remark"]) not in n(r["nm_trade"]) and "경조사비 지급" not in str(r["nm_remark"])


def build():
    out, none = [], []
    seen = set()
    for no, name, biz in X.targets():
        if biz in seen:   # 명단에 두 번 있는 회사(에코실리카 75·90)
            continue
        seen.add(biz); F = files(no)
        if not F:
            none.append(f"{no} {name}")
        for f in F:
            d = json.load(open(f, encoding="utf-8")); m = re.search(r"-(\d)\.json$", f)
            for r in pick(d if isinstance(d, list) else d["gl"]):
                v, c, why = judge(r)
                out.append([no, int(m[1]) if m else "", name, "법인" if X.B.corp(biz) else "개인", v, c, why, "없어짐" if v == "표시" and lost(r) else "", r["da_date"], r["no_acct"], r["cd_acctit"], r["nm_acctit"], r["nm_trade"], r["nm_remark"], int(r["mn_bungae1"] or 0), r["sq_acttax2"], f"{datetime.datetime.fromtimestamp(os.path.getmtime(f)):%m-%d}"])
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    H = ["번호", "사업장", "상호", "구분", "판정", "코드", "이유", "적요내용", "일자", "전표", "계정코드", "계정", "거래처", "지금 적요", "금액", "줄번호", "자료일"]
    wb = openpyxl.Workbook(); s = wb.active; s.title = "회사별"
    s.append(["번호", "사업장", "상호", "구분", "01", "10", "확인필요"])
    for k in dict.fromkeys(tuple(x[:4]) for x in out):
        g = [x for x in out if tuple(x[:4]) == k]
        s.append([*k, sum(x[5] == "01" for x in g), sum(x[5] == "10" for x in g), sum(x[4] == "확인필요" for x in g)])
    w = wb.create_sheet("줄별"); w.append(H)
    for x in sorted(out, key=lambda x: (x[0], str(x[1]), x[8], x[9])):
        w.append(x)
        if x[4] != "표시" or x[7]:
            for c in w[w.max_row]:
                c.fill = PatternFill("solid", fgColor="FFF2CC")
    for sh, W_ in ((s, (6, 7, 26, 6, 7, 7, 9)), (w, (6, 7, 22, 6, 9, 6, 26, 9, 10, 7, 9, 18, 26, 30, 13, 10, 8))):
        sh.freeze_panes = "A2"; sh.auto_filter.ref = sh.dimensions
        for i, n in enumerate(W_):
            sh.column_dimensions[chr(65 + i)].width = n
        for c in sh[1]:
            c.font = Font(bold=True)
    for c in w["O"][1:]:
        c.number_format = "#,##0"
    p = os.path.join(os.path.expanduser("~"), "Desktop", f"접대비_적요코드_{X.Y}_미리보기_{datetime.date.today():%Y%m%d}.xlsx"); wb.save(p)
    back = list(openpyxl.load_workbook(p, read_only=True)["줄별"].iter_rows(values_only=True))[1:]   # 저장본 재검사
    assert len(back) == len(out) and sum(x[14] for x in back) == sum(x[14] for x in out)
    from collections import Counter
    print(p); print("줄", len(out), Counter((x[3], x[4], x[5]) for x in out), "적요 내용 없어짐", sum(bool(x[7]) for x in out))
    for r in s.iter_rows(min_row=2, values_only=True):
        print(*r)
    print("확인필요", [(x[0], x[12], x[13]) for x in out if x[4] != "표시"]); print("자료 없음", none)


def approved(path, no, sub, solo):
    import openpyxl
    rows = openpyxl.load_workbook(path, read_only=True)["줄별"].iter_rows(values_only=True); next(rows)
    return {str(r[15]): (solo if r[3] == "개인" and r[5] == "01" else r[5], (r[8], r[14], r[12] or ""), r[6] == "사용자 지정") for r in rows if r[0] == no and (r[1] or 0) == (sub or 0) and r[4] == "표시"}


def fits(r, c, me):
    """지금 장부로 다시 판정해도 승인된 코드인가. 이유가 '사용자 지정'인 줄은 카드면 01, 그 외 10 만 본다"""
    c = "01" if c == "02" else c
    return c == (("01" if str(r.get("no_exter2")) == "88" else "10") if me else judge(r)[1])


def ok_put(q, want):
    """나가도 되는 저장 = 목표 줄의 적요코드·표준 문구뿐(카드 칸은 지금 값과 같을 때만)"""
    from urllib.parse import parse_qs
    if not want or q.method != "PUT" or not q.url.split("?")[0].endswith("/sabk0102/"):
        return False
    b = parse_qs(q.post_data or ""); r, c = want
    u = {x.get("column"): str(x.get("value")) for x in json.loads(b.get("update", ["[]"])[0])}
    return b.get("sq_acttax2") == [str(r["sq_acttax2"])] and u.pop("cd_remark", None) == c and bool(STD[c].search(u.pop("nm_remark", ""))) and all(k in ("yn_card", "nm_cardgb") and v == str(r[k]) for k, v in u.items())


def do_apply(t, sheet, mx, sub, solo):
    from playwright.sync_api import sync_playwright
    no, name, biz = t; ok = approved(sheet, no, sub, solo); L = cm.Laps()
    if not ok:
        raise SystemExit("승인된 줄 없음")
    cell = X.CELL.replace("w-120", "0").replace("'gj_gubun'", "'cd_remark'")
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]; m = cm.wehago_main(ctx)
        if cm.is_login(m):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        cmo = X.B.open_sa(ctx, m, biz, name, pick=sub - 1 if sub else None)
        with X.lock():
            sa = cmo.__enter__()
        try:
            X.shut(sa); X.right_firm(sa, name)
            h = re.search(r"(\d{4}\.\d\d\.\d\d)\s*~\s*(\d{4}\.\d\d\.\d\d)", sa.locator("body").inner_text()[:300])
            if not h or not h[1] <= f"{datetime.date.today():%Y.%m.%d}" <= h[2] or not h[1].startswith(str(X.Y)):
                raise SystemExit("올해 기수가 아님 — 중단")
            beg = h[1][5:].replace(".", "")   # 올해 개업·6월 결산 회사는 1/1 시작이 아님
            X.slip_screen(sa)
            if re.search(r"일반전표입력\s*마감", sa.locator("body").inner_text()[:600]):
                raise SystemExit("마감된 기수 — 중단")
            end = f"{datetime.date.today():%m%d}"; g0 = X.W.show_period(sa, beg, end)
            old = {str(r["sq_acttax2"]): (i, r) for i, r in enumerate(g0) if r.get("da_date")}
            now = {str(r["sq_acttax2"]) for r in pick(g0)}
            row = lambda r: (r["da_date"], int(r["mn_bungae1"] or 0), r["nm_trade"] or "")
            todo = [(k, c) for k, (c, w, me) in ok.items() if k in now and row(old[k][1]) == w and fits(old[k][1], c, me)]
            print(f"{no}{'-%d' % sub if sub else ''} {name} 승인 {len(ok)} · 넣을 줄 {len(todo)} · 이미 있거나 바뀜 {len(ok) - len(todo)}", flush=True); L.lap("읽기")
            stamp = f"{datetime.datetime.now():%Y%m%d_%H%M%S}"
            json.dump(g0, open(os.path.join(X.DATA, f"적요전_{no:03d}_{sub or 0}_{stamp}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            want, blocked, done = [], [], {}

            def guard(x):
                q = x.request
                if q.method in ("GET", "OPTIONS", "HEAD") or ok_put(q, want):
                    return x.continue_()
                blocked.append((q.method, q.url.split("?")[0][-40:])); x.abort()
            sa.route("**/*", guard)
            for k, c in todo[:mx] if mx else todo:
                i, r = old[k]
                for _ in range(4):
                    X.settle(sa)
                    sa.evaluate(f"()=>Grids.getActiveGrid().setCurrent({{dataRow:{i},column:'cd_remark'}})"); X.settle(sa)
                    xy = sa.evaluate(cell, i)
                    if not xy:
                        continue
                    sa.locator("#sabk0102GridTop").click(position={"x": xy[0], "y": xy[1]}); X.settle(sa)
                    cur = sa.evaluate("()=>{const g=Grids.getActiveGrid(),c=g.getCurrent();return [c.dataRow,c.fieldName]}")
                    if cur == [i, "cd_remark"]:
                        break
                else:
                    raise SystemExit(f"{i}번 줄이 안 골라짐 — 멈춤(저장 {len(done)}줄)")
                if not X.same(sa.evaluate(f"()=>Grids.getActiveGrid().getDataProvider().getJsonRow({i})"), r):
                    raise SystemExit(f"{i}번 줄이 읽을 때와 다름 — 멈춤(저장 {len(done)}줄)")
                want[:] = [r, c]
                try:
                    with sa.expect_response(lambda x: x.request.method == "PUT" and x.url.split("?")[0].endswith("/sabk0102/"), timeout=10000) as ri:
                        sa.keyboard.type(c, delay=60); sa.wait_for_timeout(300); sa.keyboard.press("Enter")
                    if not ri.value.ok:
                        raise cm.Fail(f"응답 {ri.value.status}")
                except Exception as e:
                    sa.screenshot(path=os.path.join(X.DATA, f"적요멈춤_{no:03d}.png"))
                    raise SystemExit(f"저장 실패 — 멈춤(저장 {len(done)}줄, {r['da_date']} {r['no_acct']}): {str(e)[:100]} 막은 요청 {blocked}")
                sa.wait_for_timeout(500); want.clear(); done[k] = c
                with open(os.path.join(X.DATA, f"적요기록_{no:03d}.csv"), "a", encoding="utf-8") as lg:
                    lg.write(f"{stamp},{sub or 0},{k},{r['da_date']},{c}\n")
                if len(done) % 20 == 0:
                    print(f"  {len(done)}줄", flush=True); cm.rest(2, 3)
            sa.unroute("**/*"); L.lap("저장")
            new = {str(r["sq_acttax2"]): r for r in X.W.show_period(sa, beg, end) if r.get("da_date")}
            K = ("da_date", "no_acct", "ty_gubn", "cd_acctit", "cd_trade", "nm_trade", "mn_bungae1", "mn_bungae2", "yn_card", "nm_cardgb")
            miss = [k for k, c in done.items() if new[k]["cd_remark"] != c or not STD[c].search(str(new[k]["nm_remark"]))]
            bad = [k for k, (_, r) in old.items() if k not in new or any(r[x] != new[k][x] for x in K + (() if k in done else ("cd_remark", "nm_remark")))] + [k for k in new if k not in old]
            print(f"재조회: 저장 {len(done)} · 코드 다름 {len(miss)} · 딴 것 바뀜 {len(bad)} · 줄 {len(old)}→{len(new)} · 막은 요청 {blocked}"); L.lap("대조"); print(L)
        finally:
            cmo.__exit__(None, None, None)


def selftest():
    j = lambda k, t, m="": judge({"no_exter2": k, "nm_trade": t, "nm_remark": m})[:2]
    assert j("88", "당진아구") == ("표시", "01") and j("88", "라라플라워") == ("표시", "01") and j("88", "이종화장모상")[0] == "확인필요"
    assert j("88", "김유진차장", "김유진차장 부친상 조의금")[0] == "확인필요"
    assert j("67", "부의 김진수 빙부상") == ("표시", "10") and j("90", None, "부의금") == ("표시", "10") and j("0", "송우정", "캐디비")[0] == "확인필요" and j("89", "에스제이 플라워")[0] == "확인필요"
    c, h = {"no_exter2": "88", "nm_remark": "부친상 조의금"}, {"no_exter2": "89"}
    assert fits(c, "01", True) and not fits(c, "10", True) and fits(h, "10", True) and not fits(h, "01", True) and not fits(h, "10", False)
    from urllib.parse import urlencode
    q = lambda sq, **u: type("Q", (), {"method": "PUT", "url": "https://a/smarta/sabk0102/", "post_data": urlencode({"sq_acttax2": sq, "update": json.dumps([{"column": k, "value": v} for k, v in u.items()])})})
    w = [{"sq_acttax2": 5, "yn_card": "0", "nm_cardgb": "1"}, "10"]; s = "거래처 경조사비 지급(조정)"
    assert ok_put(q(5, cd_remark="10", nm_remark=s, yn_card=0), w) and not ok_put(q(6, cd_remark="10", nm_remark=s), w) and not ok_put(q(5, cd_remark="01", nm_remark=s), w)
    assert not ok_put(q(5, cd_remark="10", nm_remark=s, yn_card=1), w) and not ok_put(q(5, cd_remark="10", nm_remark=s, mn_bungae1=1), w) and not ok_put(q(5, cd_remark="10", nm_remark=s), [])
    print("통과")


if __name__ == "__main__":
    a = argparse.ArgumentParser(); a.add_argument("--apply", action="store_true"); a.add_argument("--rows", type=int); a.add_argument("--sub", type=int, help="같은 번호 사업장 여럿일 때(4번) 사업장 번호"); a.add_argument("--sheet"); a.add_argument("--max", type=int); a.add_argument("--solo", choices=("01", "02"), default="01"); a.add_argument("--selftest", action="store_true")
    o = a.parse_args()
    if o.selftest:
        selftest()
    elif o.apply:
        T = X.targets({o.rows})
        if len(T) != 1 or not o.sheet:
            raise SystemExit("--apply 는 --rows 회사 하나와 --sheet 미리보기.xlsx 같이")
        do_apply(T[0], o.sheet, o.max, o.sub, o.solo)
    else:
        build()
