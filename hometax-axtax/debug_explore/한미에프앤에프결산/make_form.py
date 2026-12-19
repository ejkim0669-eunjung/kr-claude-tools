# -*- coding: utf-8 -*-
"""한미에프앤에프 N월까지 결산자료입력 폼 (엑셀만, 위하고에 쓰지 않음). 2026-12-17.
본보기 없음 → 위하고 결산자료입력 그리드(read_grid.py 저장본) 그대로 A~D, 1행 제목·2행 머리.
재고 = 위하고 저장본(기말 = 기초 = 2025년 말 재고, 아니면 멈춤).
감가상각 = 고정자산관리대장(read_fa.py) 회사계상상각비(연)를 N월까지 월수로 안분 → 경비구분 500번대는 제조 '(2). 일반감가상각비',
800번대는 판관 '4). 감가상각비' 아래 B칸(노랑). 위에 걸리는 합계 줄 D 는 '위하고 값 + 상각비' 계산식.
사용: python -I make_form.py 11 grid_확인_11.json
"""
import sys, os, json, datetime, collections, calendar
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, ROOT); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import settlement_check_axtax as s
N, Y = int(sys.argv[1]), 2026
GRID = sys.argv[2]
FIRM = "한미에프앤에프"
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import outdir
OUT = outdir.out("form", f"{FIRM} {N}월 귀속 결산자료입력_{datetime.date.today():%Y%m%d}.xlsx")
YEL = PatternFill("solid", fgColor="FFFF00")


def share(r):
    """N월까지 상각액: 올해 취득분은 취득월~N월, 나머지 N개월. 회사계상상각비 = '월수' 만큼의 연 금액."""
    amt, mon, acq = int(float(r["mn_codepre"] or 0)), int(r["cnt_conts"]), str(r["da_acquire"])
    if acq[:4] == str(Y):
        assert mon == 12 - int(acq[4:6]) + 1, f"{r['nm_fixast']} 월수 {mon} ≠ 취득월로 계산"
        m = max(N - int(acq[4:6]) + 1, 0)
    else:
        assert mon == 12, f"{r['nm_fixast']} 월수 {mon}"
        m = N
    return amt, mon, m, round(amt * m / mon)


# 결산자료입력 과목 → 2025 과목. ("m", 이름) = 제조원가명세서(read_mfg_2025.py), 그 밖 = 손익계산서. 같은 이름은 제조 구간이면 제조원가명세서.
MAP = {"1. 매출액": "Ⅰ. 매출액", "2. 매출원가": "Ⅱ. 매출원가", "3. 매출총이익": "Ⅲ. 매출총이익",
       "4. 판매비와 일반관리비": "Ⅳ. 판매비와 관리비", "2). 퇴직급여(전입액)": "퇴직급여", "4). 감가상각비": "감가상각비",
       "5). 대손상각": "대손상각비", "5. 영업이익": "Ⅴ. 영업이익", "6. 영업외 수익": "Ⅵ. 영업외수익", "1). 이자수익외": "Ⅵ. 영업외수익",
       "7. 영업외 비용": "Ⅶ. 영업외비용", "1). 이자비용외": "Ⅶ. 영업외비용", "8. 법인세차감전이익": "Ⅷ. 법인세차감전이익",
       "9. 법인세등": "Ⅸ. 법인세등", "1). 법인세등": "법인세등",
       "(1). 기초 제품 재고액": "기초 제품 재고액", "(7). 기말 제품 재고액": "기말 제품 재고액"}
MMAP = {"1)원재료비": "Ⅰ. 원재료비", "원재료비": "Ⅰ. 원재료비", "(1). 기초 원재료 재고액": "기초 원재료재고액",
        "(2). 당기 원재료 매입액": "당기 원재료매입액", "(10).기말 원재료 재고액": "기말 원재료재고액",
        "2)부재료비": "Ⅱ. 부재료비", "부재료비": "Ⅱ. 부재료비", "(1). 기초 부재료 재고액": "기초 부재료재고액",
        "(2). 당기 부재료 매입액": "당기 부재료매입액", "(10).기말 부재료 재고액": "기말 부재료재고액",
        "3)노 무 비": "Ⅲ. 노무비", "(1). 급여": "급여", "(2). 상여금": "상여금", "(3). 퇴직급여(전입액)": "퇴직급여",
        "7)경  비": "Ⅳ. 경비", "(2). 일반감가상각비": "감가상각비", "8)당기 총제조비용": "Ⅴ. 당기총제조비용",
        "(4). 기말 재공품 재고액": "Ⅸ. 기말재공품재고액", "9)당기완성품제조원가": "ⅩⅠ. 당기제품제조원가"}


def compare_2025(ws, grid, names, R, pl):
    """I~O 칸: 2026 값 · 2025 연간 · 2025×N/12 · 차이 · 매출대비 두 해 · %p. 돌려줌 (2025 값 넣은 줄 수, 2025에만 있는 과목)"""
    mfg = json.load(open(os.path.join(HERE, "mfg_2025.json"), encoding="utf-8"))[0]["body"]
    pv = {x["nm_acctit"].strip(): int(float(x["mn_btotal1"] or 0) or float(x["mn_btotal2"] or 0)) for x in pl}
    mv = {x["nm_pname"].strip(): int(float(x["before_p"] or 0) or float(x["before_sum"] or 0)) for x in mfg}
    assert len(pv) == len(pl) and len(mv) == len(mfg), "2025 과목 이름 겹침"
    assert pv["Ⅱ. 매출원가"] == pv["제품매출원가"] and mv["ⅩⅠ. 당기제품제조원가"] == pv["당기 제품 제조원가"], "2025 손익↔제조원가 안 맞음"
    m0, m1 = R("2. 매출원가"), R("3. 매출총이익")   # 제조 구간
    s0 = R("4. 판매비와 일반관리비")
    used_p, used_m = set(), set()
    val = {}
    for i, g in enumerate(grid):
        r, n = 3 + i, names[i]
        in_m = m0 < r < m1
        if in_m and n in MMAP: val[r] = mv[MMAP[n]]; used_m.add(MMAP[n])
        elif in_m and n == "(1). 복리후생비 외": val[r] = mv["Ⅳ. 경비"] - mv.get("감가상각비", 0)
        elif in_m and n in mv and R("(1). 복리후생비 외") < r < R("(2). 일반감가상각비"): val[r] = mv[n]; used_m.add(n)
        elif n in MAP: val[r] = pv[MAP[n]]; used_p.add(MAP[n])
        elif n == "1). 직원급여 외": val[r] = pv["Ⅳ. 판매비와 관리비"] - sum(pv.get(k, 0) for k in ("퇴직급여", "감가상각비", "대손상각비"))
        elif not in_m and r > s0 and n in pv and R("1). 직원급여 외") < r < R("2). 퇴직급여(전입액)"): val[r] = pv[n]; used_p.add(n)
        elif not in_m and n in pv and r < m0: val[r] = pv[n]; used_p.add(n)   # 제품매출·임대료수입
        elif not in_m and n in pv and r > R("5. 영업이익"): val[r] = pv[n]; used_p.add(n)   # 이자수익·잡이익·이자비용·잡손실
        elif n == "제품매출원가": val[r] = pv["제품매출원가"]; used_p.add(n)
    # 2025에만 있는 세부 과목(값 있는 것)
    skip_p = {"기초 제품 재고액", "당기 제품 제조원가", "기말 제품 재고액", "Ⅹ. 당기순이익"}
    only = [f"손익 {k}" for k, v in pv.items() if v and k not in used_p and k not in skip_p and not k.startswith(("Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ", "Ⅴ", "Ⅵ", "Ⅶ", "Ⅷ", "Ⅸ"))]
    only += [f"제조 {k}" for k, v in mv.items() if v and k not in used_m and not k[:1] in "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"]
    rs = R("1. 매출액")
    heads = [f"{Y}년 1~{N}월", f"{Y-1}년 1~12월", f"{Y-1}년×{N}/12", f"차이({Y}−환산)", f"{Y} 매출대비", f"{Y-1} 매출대비", "비율 차이(%p)"]
    for c, h in enumerate(heads, 9):
        ws.cell(2, c, h).font = Font(bold=True); ws.cell(2, c).alignment = Alignment(horizontal="center")
    for i in range(len(grid)):
        r = 3 + i
        ws.cell(r, 9, f'=IF(D{r}="",C{r},D{r})')
        if r in val:
            ws.cell(r, 10, val[r]); ws.cell(r, 11, f"=J{r}*{N}/12"); ws.cell(r, 12, f"=I{r}-K{r}")
            ws.cell(r, 14, f"=J{r}/J${rs}"); ws.cell(r, 15, f"=M{r}-N{r}")
        ws.cell(r, 13, f"=I{r}/I${rs}")
        for c in (9, 10, 11, 12): ws.cell(r, c).number_format = "#,##0;[Red]-#,##0"
        for c in (13, 14, 15): ws.cell(r, c).number_format = "0.0%;[Red]-0.0%"
    from openpyxl.formatting.rule import FormulaRule
    ws.conditional_formatting.add(f"O3:O{2+len(grid)}", FormulaRule(formula=[f'AND(ISNUMBER(O3),ABS(O3)>=0.01)'], fill=PatternFill("solid", fgColor="FCE4D6")))
    note = 3 + len(grid) + 1
    ws.cell(note, 9, f"2025 = 위하고 손익계산서·제조원가명세서 전기 칸. '외' 줄 = 합계 − 따로 있는 줄. 감가상각 아래 자산별은 2025 나눔 없음. %p 1 이상 주황.")
    ws.cell(note + 1, 9, "2025에만 있는 과목: " + (", ".join(only) if only else "없음"))
    for c, w in zip("IJKLMNO", (16, 16, 16, 16, 11, 11, 11)): ws.column_dimensions[c].width = w
    return len(val), only


def compare_grid2025(wb, grid, names, rs):
    """시트 '2025 결산자료입력 비교': 2026(Sheet1 I칸) ↔ 2025 결산자료입력(read_grid_2025.py, 1~12월 저장본) 같은 과목 줄. 줄 맞춤 = difflib."""
    import difflib
    g25 = json.load(open(os.path.join(HERE, "grid_2025.json"), encoding="utf-8"))
    n25 = [g["nm_item"].strip() for g in g25]
    v25 = lambda g: (g.get("p2") or 0) or (g.get("p1") or 0) or (g.get("p0") or 0)   # 합계 → 정리사항 → 결산분개(2025는 마감 때 전표추가해 세부 줄이 결산분개에만 있음)
    pair = {}
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, names, n25, autojunk=False).get_opcodes():
        if op == "equal": pair.update({i1 + k: j1 + k for k in range(i2 - i1)})
    only26 = [names[i] for i in range(len(names)) if i not in pair]
    only25 = [n25[j] for j in range(len(n25)) if j not in pair.values() and v25(g25[j])]
    c = wb.create_sheet("2025 결산자료입력 비교")
    c["A1"] = f"{FIRM} 결산자료입력 비교 — {Y}년 1~{N}월(Sheet1 I칸) ↔ {Y-1}년 1~12월(위하고 {Y-1} 결산자료입력 저장본)"; c["A1"].font = Font(bold=True, size=12)
    heads = ["과목", f"{Y}년 1~{N}월", f"{Y-1}년 1~12월", f"{Y-1}년×{N}/12", f"차이({Y}−환산)", f"{Y} 매출대비", f"{Y-1} 매출대비", "비율 차이(%p)"]
    for k, h in enumerate(heads, 1):
        c.cell(2, k, h).font = Font(bold=True); c.cell(2, k).alignment = Alignment(horizontal="center")
    r25 = 3 + pair[rs - 3]
    for i in range(len(grid)):
        r = 3 + i
        c.cell(r, 1, grid[i]["nm_item"]); c.cell(r, 2, f"=Sheet1!I{r}"); c.cell(r, 6, f"=B{r}/B${rs}")
        if i in pair:
            v = v25(g25[pair[i]])
            if v: c.cell(r, 3, v)
            c.cell(r, 4, f"=C{r}*{N}/12"); c.cell(r, 5, f"=B{r}-D{r}")
            c.cell(r, 7, f"=C{r}/C${rs}"); c.cell(r, 8, f"=F{r}-G{r}")
        for k in (2, 3, 4, 5): c.cell(r, k).number_format = "#,##0;[Red]-#,##0"
        for k in (6, 7, 8): c.cell(r, k).number_format = "0.0%;[Red]-0.0%"
        if names[i].startswith(tuple("123456789")) and ". " in names[i][:3]: c.cell(r, 1).font = Font(bold=True)
    from openpyxl.formatting.rule import FormulaRule
    c.conditional_formatting.add(f"H3:H{2+len(grid)}", FormulaRule(formula=["AND(ISNUMBER(H3),ABS(H3)>=0.01)"], fill=PatternFill("solid", fgColor="FCE4D6")))
    note = 4 + len(grid)
    c.cell(note, 1, f"{Y-1} 값 = 결산금액(합계), 없으면 결산정리사항, 그것도 없으면 결산분개. {Y} 감가상각은 고정자산관리대장 안분(생산설비 제조로). {Y} 재고는 {Y-1}년 말 그대로·퇴직급여 미계상. %p 1 이상 주황.")
    c.cell(note + 1, 1, f"{Y}에만 있는 줄: {', '.join(only26) or '없음'} / {Y-1}에만 있는 줄(값 있음): {', '.join(only25) or '없음'}")
    c.column_dimensions["A"].width = 34
    for k, w in zip("BCDEFGH", (17, 17, 17, 17, 11, 11, 11)): c.column_dimensions[k].width = w
    c.freeze_panes = "B3"
    return pair, g25, only26, only25


def main():
    grid = json.load(open(os.path.join(HERE, GRID), encoding="utf-8"))
    names = [g["nm_item"].strip() for g in grid]
    row = {}
    for i, n in enumerate(names): row.setdefault(n, []).append(3 + i)
    R = lambda n, k=0: row[n][k]
    G = lambda n, k=0: grid[R(n, k) - 3]
    for a, b in [("(1). 기초 원재료 재고액", "(10).기말 원재료 재고액"), ("(1). 기초 부재료 재고액", "(10).기말 부재료 재고액"),
                 ("(1). 기초 제품 재고액", "(7). 기말 제품 재고액")]:
        assert G(a)["p1"] == G(b)["p1"], f"{b} ≠ {a} — 위하고 저장본 재고가 2025년 말이 아님"
    assert not (G("(4). 기말 재공품 재고액")["p1"] or 0), "기말 재공품 있음 — 사람 확인"
    fa = json.load(open(os.path.join(HERE, "fa_2026.json"), encoding="utf-8"))["rows"]
    assets = [r for r in fa if r.get("cd_acctit")]
    subs = [r for r in fa if not r.get("cd_acctit")]
    # 사용자 2026-12-17: 대장에 800번대(판관)로 된 생산설비는 제조로. 차량운반구·비품·이름에 '임대'(덕암임대 건물)는 판관 그대로
    # 사용자 2026-12-18: 건물은 대장 구분과 상관없이 전부 판관, 구축물은 전부 제조
    for r in assets:
        r["ty_cost_org"] = r["ty_cost"]
        if r["nm_acctit"] in ("건물", "구축물"):
            r["ty_cost"] = "800번대" if r["nm_acctit"] == "건물" else "500번대"
        elif r["ty_cost"] == "800번대" and r["nm_acctit"] not in ("차량운반구", "비품") and "임대" not in r["nm_fixast"]:
            r["ty_cost"] = "500번대"
    assert all(r["ty_cost"] == ("800번대" if r["nm_acctit"] == "건물" else "500번대") for r in assets if r["nm_acctit"] in ("건물", "구축물"))
    print("판관→제조 옮긴 자산", sum(r["ty_cost"] != r["ty_cost_org"] and r["ty_cost"] == "500번대" for r in assets), "개 · 제조→판관",
          sum(r["ty_cost"] != r["ty_cost_org"] and r["ty_cost"] == "800번대" for r in assets), "개")
    assert not any(r.get("da_trananddisuse") for r in assets), "양도·폐기 자산 있음 — 사람 확인"
    by = collections.OrderedDict()
    for r in assets: by.setdefault(r["nm_acctit"], []).append(r)
    assert len(by) == len(subs), f"계정 {len(by)} ≠ 소계 줄 {len(subs)}"
    for (k, rs), sub in zip(by.items(), subs):
        assert sum(int(float(x["mn_codepre"] or 0)) for x in rs) == int(float(sub["mn_codepre"] or 0)), f"{k} 소계 다름"
    # (구분, 계정) → N월까지 상각비. 500번대=제조, 800번대=판관
    dep = collections.Counter()
    for r in assets:
        assert r["ty_cost"] in ("500번대", "800번대"), f"{r['nm_fixast']} 경비구분 {r['ty_cost']}"
        dep[(r["ty_cost"], r["nm_acctit"])] += share(r)[3]
    # 위하고 그리드에 상각 줄이 이미 있으면 겹침 → 멈춤
    hm, hs = R("(2). 일반감가상각비"), R("4). 감가상각비")
    for h in (hm, hs):
        for r in range(h, h + 9):
            g = grid[r - 3]; assert not (g["p0"] or g["p1"] or g["p2"]), f"{names[r-3]} 에 위하고 값이 이미 있음"

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
    last = calendar.monthrange(Y, N)[1]
    ws["A1"] = f"{FIRM} {Y}.{N:02d}.{last} (위하고 {datetime.date.today():%Y.%m.%d} 조회)"; ws["A1"].font = Font(bold=True, size=12)
    ws["F1"] = f"기말재고=2025년 말 재고(기초와 같음, 위하고 저장본), 감가상각비=고정자산관리대장 {N}월까지 안분(노란 칸), 생산설비는 제조로"
    for c, v in enumerate(["과목", "결산분개", "결산정리사항", "결산금액(합계)", "메모"], 1):
        ws.cell(2, c, v).font = Font(bold=True); ws.cell(2, c).alignment = Alignment(horizontal="center")
    for i, g in enumerate(grid):
        r = 3 + i
        ws.cell(r, 1, g["nm_item"])
        for c, k in ((2, "p0"), (3, "p1"), (4, "p2")):
            v = g.get(k) or 0
            ws.cell(r, c, v if v else None).number_format = "#,##0"
    # 상각 줄 B칸
    for h, cost in ((hm, "500번대"), (hs, "800번대")):
        kids = range(h + 1, h + 9)
        for r in kids:
            v = dep.get((cost, names[r - 3]))
            if v:
                ws.cell(r, 2).value = v; ws.cell(r, 2).fill = YEL
                ws.cell(r, 4).value = f"=B{r}"
        ws.cell(h, 4).value = f"=SUM(D{h+1}:D{h+8})"; ws.cell(h, 4).fill = YEL
        ws.cell(h, 5).value = f"고정자산 {cost} {N}월까지 안분"
    # 위에 걸리는 합계 줄: 위하고 값 ± 상각
    up_m = ["7)경  비", "8)당기 총제조비용", "9)당기완성품제조원가", "제품매출원가", "2. 매출원가"]
    for n in up_m:
        r = R(n); ws.cell(r, 4).value = f"={G(n)['p2'] or 0}+D{hm}"; ws.cell(r, 4).fill = YEL
    r = R("3. 매출총이익"); ws.cell(r, 4).value = f"={G('3. 매출총이익')['p2'] or 0}-D{hm}"; ws.cell(r, 4).fill = YEL
    r = R("4. 판매비와 일반관리비"); ws.cell(r, 4).value = f"={G('4. 판매비와 일반관리비')['p2'] or 0}+D{hs}"; ws.cell(r, 4).fill = YEL
    for n in ("5. 영업이익", "8. 법인세차감전이익"):
        r = R(n); ws.cell(r, 4).value = f"={G(n)['p2'] or 0}-D{hm}-D{hs}"; ws.cell(r, 4).fill = YEL
    ws.cell(R("8. 법인세차감전이익"), 5).value = "위하고 결산금액 − 감가상각비(제조·판관)"
    # 이익율: 올해 = 세전이익 D ÷ 매출액 D(식), 2025 = read_pl_2025.py 저장본(손익계산서 전기 칸) 세전이익 ÷ 매출액
    pl = json.load(open(os.path.join(HERE, "pl_2025.json"), encoding="utf-8"))[0]["body"]
    pg = lambda n: [x for x in pl if x["nm_acctit"].strip() == n]
    ps, pe = pg("Ⅰ. 매출액"), pg("Ⅷ. 법인세차감전이익"); assert len(ps) == len(pe) == 1
    rate25 = round(float(pe[0]["mn_btotal2"]) / float(ps[0]["mn_btotal2"]), 4)
    assert abs(rate25 * 100 - float(pe[0]["percent2"])) < 0.01, "2025 이익율 ≠ 위하고 비율 칸"
    re_ = R("8. 법인세차감전이익")
    ws.cell(re_, 6, f"{Y}년 이익율({N}월까지)").font = Font(bold=True)
    ws.cell(re_, 7, f"=D{re_}/D{R('1. 매출액')}").number_format = "0.00%"; ws.cell(re_, 7).fill = YEL
    ws.cell(re_ + 1, 6, f"{Y-1}년 이익율").font = Font(bold=True)
    ws.cell(re_ + 1, 7, rate25).number_format = "0.00%"
    ws.cell(re_ + 1, 8, "위하고 손익계산서 전기(2025) 세전이익÷매출액")
    ws.column_dimensions["F"].width = 22; ws.column_dimensions["G"].width = 12
    ws.column_dimensions["A"].width = 34
    for c in "BCD": ws.column_dimensions[c].width = 18
    ws.column_dimensions["E"].width = 34
    cmp_rows, only25 = compare_2025(ws, grid, names, R, pl)
    pair, g25, only26g, only25g = compare_grid2025(wb, grid, names, R("1. 매출액"))
    # 안분 근거 시트
    a = wb.create_sheet("감가상각 안분")
    a.append([f"고정자산관리대장 {Y} 회사계상상각비(연) → 1~{N}월 안분 (올해 취득분 = 취득월~{N}월). 대장 800번대 생산설비는 제조로 옮김(차량·비품은 판관), 건물은 전부 판관·구축물은 전부 제조"]); a["A1"].font = Font(bold=True)
    a.append(["계정", "경비구분", "자산명", "취득일", "상각월수(연)", "회사계상상각비(연)", f"{N}월까지 월수", f"{N}월까지 상각비", "대장 경비구분"])
    for k, rs in by.items():
        for x in sorted(rs, key=lambda x: x["ty_cost"]):
            amt, mon, m, v = share(x)
            d = str(x["da_acquire"])
            a.append([k, x["ty_cost"], x["nm_fixast"], f"{d[:4]}-{d[4:6]}-{d[6:]}", mon, amt, m, v, x["ty_cost_org"] + ((" → 제조로 옮김" if x["ty_cost"] == "500번대" else " → 판관으로 옮김") if x["ty_cost"] != x["ty_cost_org"] else "")])
        for cost in ("500번대", "800번대"):
            if any(x["ty_cost"] == cost for x in rs):
                a.append([f"{k} 소계", cost, "", "", "", sum(share(x)[0] for x in rs if x["ty_cost"] == cost), "", dep[(cost, k)]])
                a.cell(a.max_row, 1).font = Font(bold=True)
    a.append([]); a.append(["합계", "500번대(제조)", "", "", "", "", "", sum(v for (c, _), v in dep.items() if c == "500번대")])
    a.append(["합계", "800번대(판관)", "", "", "", "", "", sum(v for (c, _), v in dep.items() if c == "800번대")])
    for c, w in zip("ABCDEFGHI", (14, 10, 34, 12, 12, 18, 12, 18, 22)): a.column_dimensions[c].width = w
    for rr in a.iter_rows(min_row=3):
        for c in rr[5:8]:
            if isinstance(c.value, int): c.number_format = "#,##0"
    tmp = OUT + ".tmp.xlsx"; wb.save(tmp); os.replace(tmp, OUT)

    # 재검사: 다시 열어 위하고 값·상각 칸·합계 대조
    b = openpyxl.load_workbook(OUT).active
    bad = []
    edited = {R(n) for n in up_m + ["3. 매출총이익", "4. 판매비와 일반관리비", "5. 영업이익", "8. 법인세차감전이익"]} | {hm, hs}
    for i, g in enumerate(grid):
        r = 3 + i
        if b.cell(r, 1).value != g["nm_item"]: bad.append(f"{r}행 과목")
        if (b.cell(r, 3).value or 0) != (g.get("p1") or 0): bad.append(f"C{r} 위하고와 다름")
        if r not in edited and not (hm < r <= hm + 8 or hs < r <= hs + 8) and (b.cell(r, 4).value or 0) != (g.get("p2") or 0): bad.append(f"D{r} 위하고와 다름")
    for h, cost in ((hm, "500번대"), (hs, "800번대")):
        got = sum(b.cell(r, 2).value or 0 for r in range(h + 1, h + 9))
        want = sum(v for (c, _), v in dep.items() if c == cost)
        if got != want: bad.append(f"{cost} 상각 칸 합 다름")
    if sum(dep.values()) != sum(share(x)[3] for x in assets): bad.append("상각 합계")
    if b.cell(re_ + 1, 7).value != rate25 or not str(b.cell(re_, 7).value).startswith("=D"): bad.append("이익율 칸")
    for n, k in (("8. 법인세차감전이익", "Ⅷ. 법인세차감전이익"), ("1. 매출액", "Ⅰ. 매출액")):
        if b.cell(R(n), 10).value != int(float(pg(k)[0]["mn_btotal2"])): bad.append(f"2025 {n} 칸")
    cg = openpyxl.load_workbook(OUT)["2025 결산자료입력 비교"]
    for n, k in (("1. 매출액", "Ⅰ. 매출액"), ("8. 법인세차감전이익", "Ⅷ. 법인세차감전이익")):
        if cg.cell(R(n), 3).value != int(float(pg(k)[0]["mn_btotal2"])): bad.append(f"2025 결산자료입력 {n} ≠ 손익계산서 전기")
    if len(pair) < len(grid) - 3: bad.append(f"2025 줄 맞춤 {len(pair)}/{len(grid)}")
    errs = s.excel_errors(OUT)
    print(f"2025 비교: {cmp_rows}줄에 값, 2025에만 있는 과목: {only25 or '없음'}")
    print(f"2025 결산자료입력 비교: {len(pair)}줄 맞춤, 2026만 {only26g}, 2025만(값) {only25g}")
    # 올해 이익율 값(식 계산): 위하고 세전 − 상각 ÷ 매출
    rate26 = ((G("8. 법인세차감전이익")["p2"] or 0) - sum(dep.values())) / G("1. 매출액")["p2"]
    print(f"이익율 {Y}({N}월까지, 상각 반영) {rate26:.2%} / {Y-1} {rate25:.2%}")
    tm = sum(v for (c, _), v in dep.items() if c == "500번대"); ts = sum(v for (c, _), v in dep.items() if c == "800번대")
    yr = sum(share(x)[0] for x in assets)
    print(f"자산 {len(assets)}개, 연 회사계상상각비 {s.dig(yr)} → {N}월까지 제조 {s.dig(tm)} / 판관 {s.dig(ts)} / 합 {s.dig(tm+ts)}")
    print("[재검사]", bad or "통과", "[엑셀 오류]", errs or "없음")
    print("저장:", OUT)


if __name__ == "__main__":
    main()
