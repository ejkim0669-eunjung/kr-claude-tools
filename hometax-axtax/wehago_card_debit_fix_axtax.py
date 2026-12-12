# -*- coding: utf-8 -*-
"""위하고 SmartA 자동전표처리 신용카드(국세청)매입 — 아직 안 보낸 줄(확정가능·미추천)의 차변계정을
지난 파일 기준 계정(card_debit_check_axtax: 같은 사업자번호 최다 계정, (판) 떼고)으로 고친다.

인자만 = 미리보기(읽기만): 줄마다 같음/기준소수/고침/새거래처/확인필요 → 바탕화면 <firm>_카드차변고치기_YYYYMMDD.xlsx
--apply = ★쓰기(사람 '실제 수정' 뒤): '고침' 줄만 차변계정 칸에 코드 → 줄마다 다시 읽어 확인 → 끝에 전체 다시 읽어
          고친 줄 말고 바뀐 줄 없음 확인. 전표전송은 하지 않는다(자동전표 전송 명령이 함).
확인필요 = 기준 계정 코드를 화면에서 못 찾음 / 공제(유형≠3) 줄을 차량유지·여비교통·접대(업무추진)비로 바꾸게 됨(공제 판단 사람).
전표확정 줄(이미 보낸 줄)은 안 건드림 — 신고한 자료.

--xlsx 고칠표.xlsx = 기준 대신 보내 준 엑셀의 계정대로(2026-12-11). 칸은 머리글 이름으로:
  계정 = '바꿀 계정' 칸(이 스크립트 결과 엑셀) 없으면 '차변계정'/'계정과목'(위하고 내려받은 엑셀). 이름이나 5자리 코드.
  줄 찾기 = '키' 칸(이 스크립트 결과 엑셀) 없으면 일자+사업자번호+합계(같은 값 줄이 여럿이면 수가 같고 계정이 같을 때만 순서대로).
  결과: 고침 / 같음 / 전송됨(안 고침) / 기간 밖(--from 앞) / 못 찾음 / 확인필요.
python -I wehago_card_debit_fix_axtax.py [--firm 큐플러스] [--from 0101] [--xlsx 고칠표.xlsx] [--apply] [--max N] [--years 2025,2026]
준비: 9333 크롬 위하고 로그인, 메인 탭 하나. 위하고 Esc 키 안 씀. 화면지도 섹션 48.
"""
import argparse, collections, datetime, importlib.util, os, re, sys, time
import openpyxl
from openpyxl.styles import PatternFill

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))


def _load(name, file):
    spec = importlib.util.spec_from_file_location(name, os.path.join(HERE, file))
    m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
    return m


au = _load("au", "wehago_autoslip_send_axtax.py")   # SmartA 열기·카드 화면 조건·칸 고치기 부품
cd = _load("cd", "card_debit_check_axtax.py")        # 기준 파일 읽기·판정
NOGONG = re.compile("차량유지|여비교통|접대|업무추진")
ROWS = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
    r.push({key:v.da_sbook+'-'+v.sq_sbook, da:String(v.da_sbook), st:String(v.ty_jungstat), nm:String(v.nm_trade||'').trim(),
      biz:String(v.bisocial_no||'').replace(/\\D/g,''), mth:String(v.ty_mth2), cha:String(v.nm_acctit_cha||''),
      chacd:String(v.cd_acctit_cha||''), dae:String(v.nm_acctit_dae||''), remark:String(v.nm_remark||'').trim(), total:Number(v.mn_total)||0})}
  return r}"""
ST = {"1": "확정가능", "2": "전표확정", "5": "미추천"}


def plan(rows, base, since, unrec=None):
    """→ [(row, 결과, 기준글, 바꿀코드)]. 안 보낸 줄(1·5)·since 이후만.
    unrec = 계정 이름: 기준 없는(새거래처) 미추천 줄에 넣을 계정(사람이 정함, 2026-12-11 큐플러스 '소모품비')."""
    code = collections.defaultdict(collections.Counter)  # 계정 이름((판) 뗌) → 화면에 쓰인 코드
    for r in rows:
        if r["chacd"] not in ("", "None") and r["cha"] not in ("", "미추천"):
            code[cd.bare(r["cha"])][r["chacd"]] += 1
    out = []
    for r in rows:
        if r["st"] not in ("1", "5") or r["da"] < since:
            continue
        res, txt = cd.judge(r["cha"], base.get(r["biz"])) if r["biz"] else ("새거래처", "")
        new = None
        want = None
        if res == "다름":
            want = base[r["biz"]].most_common(1)[0][0]
        elif res == "새거래처" and unrec and r["cha"] in ("", "미추천"):
            want = cd.bare(unrec)
        if want:
            if r["mth"] != "3" and NOGONG.search(want):
                res = f"확인필요: 공제 줄을 {want}로"
            elif len(code[want]) != 1:
                res = f"확인필요: '{want}' 코드 {len(code[want])}개"
            else:
                res, new = "고침", next(iter(code[want]))
        out.append((r, res, txt, new))
    return out


def read_fix(path):
    """고칠표 → [{n(엑셀 행), key, da, biz, total, want}]. 계정 빈 줄은 뺌."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h).strip() if h is not None else "" for h in next(it)]
    col = {h: i for i, h in enumerate(head) if h}
    acc = next((col[h] for h in ("바꿀 계정", "차변계정", "계정과목") if h in col), None)
    bz = next((col[h] for h in ("사업자등록번호", "사업자번호") if h in col), None)
    if acc is None or ("키" not in col and (bz is None or "일자" not in col or "합계" not in col)):
        raise SystemExit(f"고칠표 칸이 모자람(계정 + 키 또는 일자·사업자번호·합계): {head}")
    out = []
    for n, r in enumerate(it, 2):
        g = lambda h: "" if h not in col or col[h] >= len(r) or r[col[h]] is None else str(r[col[h]]).strip()
        want = "" if acc >= len(r) or r[acc] is None else str(r[acc]).strip()
        if not want:
            continue
        da = re.sub(r"\D", "", g("일자"))
        if len(da) == 4:  # 위하고 내려받은 엑셀: 연도 칸 + 'MM-DD'
            da = (g("연도") or str(datetime.date.today().year))[:4] + da
        tot = g("합계").replace(",", "")
        out.append({"n": n, "key": g("키"), "da": da, "biz": re.sub(r"\D", "", g(head[bz]) if bz is not None else ""),
                    "total": int(float(tot)) if tot else None, "want": want})
    return out


def plan_xlsx(rows, fix, since):
    """→ [(고칠표 줄, 화면 줄 또는 None, 결과, 바꿀 코드)]."""
    code = collections.defaultdict(collections.Counter)
    for r in rows:
        if r["chacd"] not in ("", "None") and r["cha"] not in ("", "미추천"):
            code[cd.bare(r["cha"])][r["chacd"]] += 1
    bykey = {r["key"]: r for r in rows}
    grid = collections.defaultdict(list)
    for r in rows:
        grid[(r["da"], r["biz"], r["total"])].append(r)
    xs = collections.defaultdict(list)
    for x in fix:
        if not x["key"]:
            xs[(x["da"], x["biz"], x["total"])].append(x)
    pair = {}
    for k, group in xs.items():
        g = sorted(grid.get(k, []), key=lambda r: r["key"])
        if not g:
            continue
        if len(g) != len(group) or len({cd.bare(x["want"]) for x in group}) != 1:
            for x in group:
                pair[x["n"]] = f"확인필요: 같은 일자·번호·합계 화면 {len(g)}줄 / 엑셀 {len(group)}줄"
            continue
        for x, r in zip(group, g):
            pair[x["n"]] = r
    out = []
    for x in fix:
        r = bykey.get(x["key"]) if x["key"] else pair.get(x["n"])
        if isinstance(r, str):
            out.append((x, None, r, None)); continue
        if r is None:
            out.append((x, None, "못 찾음", None)); continue
        if r["st"] == "2":  # 계정이 엑셀과 같은지만 적음(유형 3=일반전표로 간 줄, 그 밖=매입매출전표)
            same = cd.bare(x["want"]) == cd.bare(r["cha"]) or x["want"] == r["chacd"]
            out.append((x, r, "전송됨(안 고침)" + ("" if same else f": 계정 다름 유형{r['mth']}"), None)); continue
        if r["da"] < since:
            out.append((x, r, "기간 밖", None)); continue
        w = x["want"]
        if re.fullmatch(r"\d{5}", w):
            new = w
            name = next((nm for nm, c in code.items() if w in c), "")
        else:
            name = cd.bare(w)
            new = next(iter(code[name])) if len(code[name]) == 1 else None
        if new == r["chacd"]:
            out.append((x, r, "같음", None))
        elif r["mth"] != "3" and NOGONG.search(name or w):
            out.append((x, r, f"확인필요: 공제 줄을 {name or w}로", None))
        elif not new:
            out.append((x, r, f"확인필요: '{w}' 코드 {len(code[name])}개", None))
        else:
            out.append((x, r, "고침", new))
    return out


def selftest():
    C = collections.Counter
    base = {"1": C({"소모품비": 5}), "2": C({"여비교통비": 3}), "3": C({"도서비": 2})}
    rows = [dict(key="a", da="20261101", st="1", nm="x", biz="1", mth="57", cha="(판)복리후생비", chacd="81100", total=1),
            dict(key="b", da="20261101", st="2", nm="y", biz="1", mth="57", cha="(판)소모품비", chacd="83000", total=1),
            dict(key="c", da="20261101", st="1", nm="z", biz="2", mth="57", cha="(판)소모품비", chacd="83000", total=1),
            dict(key="d", da="20261101", st="5", nm="w", biz="1", mth="3", cha="미추천", chacd="", total=1),
            dict(key="e", da="20261101", st="1", nm="v", biz="3", mth="3", cha="소모품비", chacd="83000", total=1),
            dict(key="f", da="20251231", st="1", nm="u", biz="1", mth="3", cha="수선비", chacd="82000", total=1)]
    got = {r["key"]: (res, new) for r, res, _, new in plan(rows, base, "20260101")}
    assert got["a"] == ("고침", "83000"), got
    assert "b" not in got and "f" not in got                    # 전표확정·지난해는 안 봄
    assert got["c"][0].startswith("확인필요: 공제"), got          # 공제 줄 → 여비교통비
    assert got["d"] == ("고침", "83000"), got                     # 미추천도 기준으로
    assert got["e"][0].startswith("확인필요: '도서비' 코드 0"), got  # 화면에 그 계정 코드 없음
    got = {r["key"]: (res, new) for r, res, _, new in plan(rows + [dict(key="g", da="20261101", st="5", nm="t", biz="9", mth="3",
            cha="미추천", chacd="", total=1)], base, "20260101", "소모품비")}
    assert got["g"] == ("고침", "83000"), got   # 새거래처 미추천 → 사람이 정한 계정
    # 고칠표대로
    grid = [dict(key="k1", da="20261005", st="1", nm="a", biz="111", mth="3", cha="(판)복리후생비", chacd="81100", total=1000),
            dict(key="k2", da="20261005", st="1", nm="b", biz="222", mth="3", cha="(판)소모품비", chacd="83000", total=500),
            dict(key="k3", da="20261005", st="1", nm="b", biz="222", mth="3", cha="(판)소모품비", chacd="83000", total=500),
            dict(key="k4", da="20260930", st="1", nm="c", biz="333", mth="3", cha="(판)소모품비", chacd="83000", total=700),
            dict(key="k5", da="20261006", st="2", nm="d", biz="444", mth="3", cha="(판)소모품비", chacd="83000", total=900),
            dict(key="k6", da="20261007", st="1", nm="e", biz="555", mth="57", cha="(판)소모품비", chacd="83000", total=300)]
    fix = [dict(n=2, key="", da="20261005", biz="111", total=1000, want="소모품비"),
           dict(n=3, key="", da="20261005", biz="222", total=500, want="81100"),
           dict(n=4, key="", da="20261005", biz="222", total=500, want="81100"),
           dict(n=5, key="k4", da="", biz="", total=None, want="복리후생비"),
           dict(n=6, key="", da="20261006", biz="444", total=900, want="복리후생비"),
           dict(n=7, key="", da="20261007", biz="555", total=300, want="(판)여비교통비"),
           dict(n=8, key="", da="20261008", biz="999", total=1, want="소모품비"),
           dict(n=9, key="", da="20261007", biz="555", total=300, want="소모품비")]
    got = {x["n"]: (res, new) for x, _, res, new in plan_xlsx(grid, fix, "20261001")}
    assert got[2] == ("고침", "83000") and got[3] == ("고침", "81100") and got[4] == ("고침", "81100"), got
    assert got[5][0] == "기간 밖" and got[6][0] == "전송됨(안 고침): 계정 다름 유형3" and got[8][0] == "못 찾음", got
    assert got[7][0].startswith("확인필요: 같은"), got   # 7·9번이 같은 줄을 가리키는데 계정이 다름
    fix[7]["want"] = "(판)여비교통비"
    got = {x["n"]: (res, new) for x, _, res, new in plan_xlsx(grid, fix, "20261001")}
    assert got[7][0].startswith("확인필요: 같은"), got   # 화면 1줄 / 엑셀 2줄
    got = {x["n"]: (res, new) for x, _, res, new in plan_xlsx(grid, fix[5:6], "20261001")}
    assert got[7][0].startswith("확인필요: 공제"), got   # 공제(57) 줄을 여비교통비로
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", default="큐플러스")
    ap.add_argument("--from", dest="since", default="0101", help="MMDD, 올해")
    ap.add_argument("--years", default="2025,2026")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--max", type=int, default=0)
    ap.add_argument("--unrec", help="새거래처 미추천 줄에 넣을 계정 이름(예: 소모품비)")
    ap.add_argument("--remark", action="store_true", help="안 보낸 줄 품명 = 거래처명(일괄변경기능 → 거래처명을품명으로일괄변경)")
    ap.add_argument("--xlsx", help="고칠표 엑셀(계정대로 고침)")
    ap.add_argument("--expect", type=int, help="고칠 줄이 이 수가 아니면 멈춤")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    t0 = time.time()
    files = [f for f in cd.glob.glob(os.path.join(cd.ROOT, "**", f"{a.firm}*신용카드(매입)*.xlsx"), recursive=True)
             if os.path.relpath(f, cd.ROOT).startswith(tuple(a.years.split(","))) and not os.path.basename(f).startswith("~$")]
    seen, brows = set(), []
    for f in files:
        k = (os.path.basename(f), os.path.getsize(f))
        if k in seen:
            continue
        seen.add(k)
        _, rows = cd.read_file(f)
        if rows:
            brows.append(rows)
    base = cd.build_base(brows)
    print(f"[기준] 파일 {len(brows)}개, 거래처 {len(base)}곳", flush=True)
    t = [x for x in au.load_targets(None) if a.firm in x[2]]
    if len(t) != 1:
        sys.exit(f"명단에서 '{a.firm}' {len(t)}곳 — 멈춤")
    idx, _, name, biz = t[0]
    since = f"{datetime.date.today().year}{a.since}"

    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
        mains = [pg for pg in ctx.pages if "wehago.com/#/main" in pg.url]
        if len(mains) != 1:
            sys.exit(f"위하고 메인 탭 {len(mains)}개 — 하나만 두세요")
        sa = au.open_smarta(ctx, mains[0], biz, name, idx)
        try:
            au.survey(sa)
            cards = sa.locator("a.data_svc_card")
            hit = [k for k, tx in enumerate(cards.all_inner_texts()) if au.parse_card(tx)[:2] == ("신용카드(국세청)", "매입")]
            if len(hit) != 1:
                raise au.Fail(f"신용카드(국세청)매입 카드 {len(hit)}개")
            with ctx.expect_page(timeout=20000) as np:
                cards.nth(hit[0]).click()
            sc = np.value
            try:
                sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
                au.cc_prepare(sc, "매입", a.since)
                sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
                rows = sc.evaluate(ROWS)
                if not rows:
                    raise au.Fail("그리드 줄 0 — 화면 확인")
                pl = plan(rows, base, since, a.unrec)
                todo = [(r, new) for r, res, _, new in pl if res == "고침"]
                xp = None
                if a.xlsx:  # 기준 대신 고칠표대로
                    xp = plan_xlsx(rows, read_fix(a.xlsx), since)
                    todo = [(r, new) for _, r, res, new in xp if res == "고침"]
                if a.max:
                    todo = todo[:a.max]
                if a.expect is not None and len(todo) != a.expect:
                    raise au.Fail(f"고칠 줄 {len(todo)} ≠ --expect {a.expect} — 멈춤")
                done = {}
                # 품명 = 거래처명 (매입 품명 규칙, 섹션 23). 안 보낸 줄·since 이후만
                rkeys = [r["key"] for r in rows if r["st"] in ("1", "5") and r["da"] >= since and r["nm"] and r["remark"] != r["nm"]] if a.remark else []
                rname = {r["key"]: r["nm"] for r in rows}
                rdone = None
                if a.apply:
                    for n, (r, new) in enumerate(todo, 1):
                        got = au.bank_cell(sc, r["key"], "nm_acctit_cha", new, grid="GRID_TOP")
                        now = sc.evaluate(au.ROW_VAL, [r["key"], "cd_acctit_cha"])
                        # 코드도움 창이 떴다 닫히면 bank_cell 은 False 여도 값은 들어감(2026-12-11 2줄) → 다시 읽은 값으로 판정
                        done[r["key"]] = "고침완료" if got is not None and now == new else f"못 고침({now})"
                        if n % 10 == 0:
                            print(f"    {n}/{len(todo)}", flush=True)
                    after = {r["key"]: r for r in sc.evaluate(ROWS) or []}
                    moved = [r["key"] for r in rows if r["key"] not in done and after.get(r["key"], {}).get("chacd") != r["chacd"]]
                    if moved:
                        print(f"[재확인] ★고치지 않은 줄 {len(moved)}개가 바뀜 — 사람 확인", flush=True)
                    wrong = [k for k in done if after.get(k, {}).get("chacd") != dict((r["key"], n) for r, n in todo)[k]]
                    print(f"[재확인] 고친 줄 {len(done)} 중 다시 읽어 다른 줄 {len(wrong)}, 다른 줄 바뀜 {len(moved)}", flush=True)
                    for k in done:
                        x = after.get(k, {})
                        print(f"    {k[:8]} 상태 {ST.get(x.get('st'), x.get('st'))} 차변 {x.get('cha')} 대변 {x.get('dae') or '(빈칸)'}", flush=True)
                    if rkeys:
                        # 1줄이면 메뉴보다 한 칸이 빠름. 일괄로 안 맞은 줄은 한 칸씩
                        left = au.name_to_good(sc, rkeys, {k: rname[k] for k in rkeys}) if len(rkeys) > 1 else list(rkeys)
                        for k in left:
                            au.bank_cell(sc, k, "nm_remark", rname[k], grid="GRID_TOP")
                        after = {r["key"]: r for r in sc.evaluate(ROWS) or []}
                        rdone = sum(1 for k in rkeys if after.get(k, {}).get("remark") == rname[k])
                        other = [r["key"] for r in rows if r["key"] not in rkeys and after.get(r["key"], {}).get("remark") != r["remark"]]
                        print(f"[품명] 대상 {len(rkeys)}줄 중 거래처명과 같아진 줄 {rdone}, 한 칸씩 {len(left)}, 다른 줄 품명 바뀜 {len(other)}", flush=True)
            finally:
                sc.close()
        finally:
            sa.close()

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "차변고치기"
    ws.append(["일자", "거래처", "사업자번호", "상태", "유형", "합계", "지금 계정", "기준계정(건수)", "결과", "바꿀 코드", "실행", "대변계정",
               "키", "바꿀 계정"])  # '바꿀 계정' 을 사람이 적어 --xlsx 로 다시 넣을 수 있게
    yel = PatternFill("solid", fgColor="FFFF00")
    tally = collections.Counter()
    for r, res, txt, new in pl:
        tally[res.split(":")[0]] += 1
        ws.append([r["da"], r["nm"], r["biz"], ST.get(r["st"], r["st"]), r["mth"], r["total"], r["cha"], txt, res, new or "",
                   done.get(r["key"], ""), r["dae"], r["key"], ""])
        if res != "같음":
            ws.cell(ws.max_row, 9).fill = yel
    ws.freeze_panes = "A2"
    if xp is not None:
        xs = wb.create_sheet("엑셀대로", 0)
        xs.append(["고칠표 행", "일자", "거래처", "상태", "지금 계정", "엑셀 계정", "결과", "바꿀 코드", "실행"])
        for x, r, res, new in xp:
            xs.append([x["n"], (r or x)["da"], (r or {}).get("nm", ""), ST.get((r or {}).get("st"), ""), (r or {}).get("cha", ""),
                       x["want"], res, new or "", done.get(r["key"], "") if r else ""])
            if res not in ("같음", "고침"):
                xs.cell(xs.max_row, 7).fill = yel
        xs.freeze_panes = "A2"
    dst = os.path.join(cd.DESK, f"{a.firm}_카드차변고치기_{datetime.date.today():%Y%m%d}.xlsx")
    try:
        wb.save(dst)
    except PermissionError:  # 그 파일이 엑셀에 열려 있음 → 시각 붙여 새 이름
        dst = dst[:-5] + f"_{datetime.datetime.now():%H%M%S}.xlsx"
        wb.save(dst)
    chk = openpyxl.load_workbook(dst, read_only=True)
    ok = sum(1 for _ in chk["차변고치기"].iter_rows(min_row=2)) == len(pl)
    if xp is not None:
        ok = ok and sum(1 for _ in chk["엑셀대로"].iter_rows(min_row=2)) == len(xp)
    print(f"[화면] 전체 {len(rows)}줄, 안 보낸 대상 {len(pl)}줄")
    print("[결과] " + " / ".join(f"{k} {n}" for k, n in tally.most_common()))
    if a.remark:
        print(f"[품명] 거래처명과 다른 줄 {len(rkeys)}" + (f", 채움 {rdone}" if rdone is not None else " (미리보기: 안 채움)"))
    if xp is not None:
        print("[엑셀대로] " + " / ".join(f"{k} {n}" for k, n in collections.Counter(res.split(":")[0] for _, _, res, _ in xp).most_common()))
    print(f"[{'실행' if a.apply else '미리보기'}] 고칠 줄 {len(todo)}" + (f", 고침완료 {sum(v == '고침완료' for v in done.values())}" if a.apply else " (고치지 않음)"))
    print(f"[재검사] 엑셀 줄 수 {'같음' if ok else '다름'}")
    print(f"[저장] {dst}")
    print(f"[시간] {time.time() - t0:.0f}초")


if __name__ == "__main__":
    main()
