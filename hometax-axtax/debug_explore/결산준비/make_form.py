# -*- coding: utf-8 -*-
"""회사(cfg, --firm) N월까지 결산자료입력 폼 (엑셀만, 위하고에 쓰지 않음). 2026-12-17.
본보기 없음 → 위하고 결산자료입력 그리드(read_grid.py 저장본) 그대로 A~D, 1행 제목·2행 머리.
재고 = 위하고 저장본(기말 = 기초 = 2025년 말 재고, 아니면 멈춤). 기말 칸이 비어 있으면(개인 의원 의약품 등) 결산정리사항 C = 기초(2025년 말 재고) 넣고 매출원가↓·이익↑ 식(2026-12-19).
감가상각 = 고정자산관리대장(read_fa.py) 회사계상상각비(연)를 N월까지 월수로 안분 → 경비구분 500번대는 제조 '(2). 일반감가상각비',
800번대는 판관 '4). 감가상각비' 아래 B칸(노랑). 위에 걸리는 합계 줄 D 는 '위하고 값 + 상각비' 계산식.
감가상각 경비구분 규칙 = 설정 dep_fixed(계정→구분)·move800_to_500(800번대 생산설비 제조로, keep 계정·이름 제외). 제조 줄이 없는 회사는 전부 판관.
사용: AX_FIRM=상호 python -I make_form.py 11 grid_확인_11.json
"""
import sys, os, re, json, datetime, collections, calendar
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, ROOT); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import settlement_check_axtax as s
N, Y = int(sys.argv[1]), 2026
GRID = sys.argv[2]
sys.path.insert(0, HERE); import cfg
FIRM = cfg.FULL
OUT = cfg.out("form", f"{cfg.NAME} {N}월 귀속 결산자료입력_{cfg.TODAY}.xlsx")
C = cfg.CONF
YEL = PatternFill("solid", fgColor="FFFF00")


def share(r):
    """N월까지 상각액: 올해 취득분은 취득월~N월, 나머지 N개월. 회사계상상각비 = '월수' 만큼의 연 금액."""
    amt, mon, acq = int(float(r["mn_codepre"] or 0)), int(r["cnt_conts"]), str(r["da_acquire"])
    if any(str(r["nm_fixast"]).startswith(k) for k in cfg.CONF.get("sold_zero", [])):   # 매각 전표에서 이미 상각(설정 sold_zero)
        return amt, mon, 0, 0
    if acq[:4] == str(Y):
        assert mon == 12 - int(acq[4:6]) + 1, f"{r['nm_fixast']} 월수 {mon} ≠ 취득월로 계산"
        m = max(N - int(acq[4:6]) + 1, 0)
    else:
        assert mon == 12, f"{r['nm_fixast']} 월수 {mon}"
        m = N
    return amt, mon, m, round(amt * m / mon)


# 결산자료입력 과목 → 2025 과목. ("m", 이름) = 제조원가명세서(read_mfg_2025.py), 그 밖 = 손익계산서. 같은 이름은 제조 구간이면 제조원가명세서.
MAP = {"8. 소득세차감전이익": "Ⅷ. 소득세 차감전 이익", "1. 매출액": "Ⅰ. 매출액", "2. 매출원가": "Ⅱ. 매출원가", "3. 매출총이익": "Ⅲ. 매출총이익",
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
    mfg = cfg.load("mfg_2025.json")[0]["body"]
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


def excel_errors(path):   # settlement_check 것과 같음 + 한글 시트 이름 출력 읽기(cp949, 그쪽은 None 으로 죽음)
    import subprocess, re as _re
    ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8;$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{path}',0,$true);$x.CalculateFull();$o=@();"
          "foreach($s in $w.Worksheets){foreach($c in $s.UsedRange.Cells){if($c.HasFormula -and $c.Text -like '#*'){$o+=$s.Name+'!'+$c.Address(0,0)}}};"
          "$w.Close($false);'ERR:'+($o -join ',')}finally{$x.Quit()}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, encoding="utf-8", errors="replace", timeout=180)
    m = _re.search(r"ERR:(.*)", r.stdout or "")
    if not m: raise SystemExit(f"엑셀 재계산 검사 실패: {(r.stderr or '').strip()[:200]}")
    return [x for x in m.group(1).strip().split(",") if x]


def compare_prev(wb, grid):
    """시트 '이전 파일 비교': AX_PREV(전에 만든 결산자료입력 엑셀, 엑셀 계산값) ↔ 이번 Sheet1 B·C·D. 과목 이름으로 줄 맞춤. 돌려줌 차이 있는 줄 수(B·C)."""
    pf = os.environ["AX_PREV"]
    pv = openpyxl.load_workbook(pf, data_only=True).active; pfm = openpyxl.load_workbook(pf).active
    num = lambda v: v if isinstance(v, (int, float)) else 0
    prow = {}
    for r in range(3, pv.max_row + 1):
        n = (pv.cell(r, 1).value or "").strip()
        if n: prow.setdefault(n, []).append(r)
    seen = {}
    c = wb.create_sheet("이전 파일 비교")
    c["A1"] = f"이전 파일: {os.path.basename(pf)} ↔ 이번(Sheet1). 이전 D = 그 파일을 엑셀에서 저장할 때 계산된 값, 이번 D = Sheet1 식. 차이 있는 칸 주황."; c["A1"].font = Font(bold=True)
    heads = ["과목", "이전 결산분개(B)", "이번 결산분개(B)", "B 차이", "이전 정리사항(C)", "이번 정리사항(C)", "C 차이", "이전 합계(D)", "이번 합계(D)", "D 차이", "이전 메모", "이번 메모"]
    for k, h in enumerate(heads, 1): c.cell(2, k, h).font = Font(bold=True)
    ORA = PatternFill("solid", fgColor="FCE4D6"); nd = 0
    for i, g in enumerate(grid):
        r, n = 3 + i, g["nm_item"].strip()
        k = seen.get(n, 0); seen[n] = k + 1
        pr = prow.get(n, [None] * (k + 1))[k] if k < len(prow.get(n, [])) else None
        c.cell(r, 1, g["nm_item"])
        if pr is None: c.cell(r, 11, "이전 파일에 없는 과목"); nd += 1; continue
        for col, sc in ((2, 2), (5, 3), (8, 4)):
            c.cell(r, col, num(pv.cell(pr, sc).value) or None)
            c.cell(r, col + 1, f"=Sheet1!{'ABCD'[sc-1]}{r}")
            c.cell(r, col + 2, f"=N({'ABCDEFGHIJ'[col]}{r})-N({'ABCDEFGHIJ'[col-1]}{r})")
            for q in range(col, col + 3): c.cell(r, q).number_format = "#,##0;[Red]-#,##0"
        c.cell(r, 11, pv.cell(pr, 5).value)   # 계산값(메모 칸이 식이면 식 대신 값)
        if num(pv.cell(pr, 2).value) != num(wb["Sheet1"].cell(r, 2).value) or num(pv.cell(pr, 3).value) != num(wb["Sheet1"].cell(r, 3).value): nd += 1
    from openpyxl.formatting.rule import FormulaRule
    for col in "DGJ":
        c.conditional_formatting.add(f"{col}3:{col}{2+len(grid)}", FormulaRule(formula=[f"ABS({col}3)>=1"], fill=ORA))
    for r in range(3, 3 + len(grid)): c.cell(r, 12, f"=IF(Sheet1!E{r}=\"\",\"\",Sheet1!E{r})")
    c.column_dimensions["A"].width = 30
    for k in "BCDEFGHIJ": c.column_dimensions[k].width = 16
    c.column_dimensions["K"].width = 40; c.column_dimensions["L"].width = 40; c.freeze_panes = "B3"
    return nd


def compare_grid2025(wb, grid, names, rs):
    """시트 '2025 결산자료입력 비교': 2026(Sheet1 I칸) ↔ 2025 결산자료입력(read_grid_2025.py, 1~12월 저장본) 같은 과목 줄. 줄 맞춤 = difflib."""
    import difflib
    g25 = cfg.load("grid_2025.json")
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
    grid = cfg.load(GRID)
    names = [g["nm_item"].strip() for g in grid]
    row = {}
    for i, n in enumerate(names): row.setdefault(n, []).append(3 + i)
    R = lambda n, k=0: row[n][k]
    G = lambda n, k=0: grid[R(n, k) - 3]
    for a, b in [("(1). 기초 원재료 재고액", "(10).기말 원재료 재고액"), ("(1). 기초 부재료 재고액", "(10).기말 부재료 재고액"),
                 ("(1). 기초 제품 재고액", "(7). 기말 제품 재고액")]:
        if a in row and b in row: assert G(a)["p1"] == G(b)["p1"], f"{b} ≠ {a} — 위하고 저장본 재고가 2025년 말이 아님"
    if "(4). 기말 재공품 재고액" in row: assert not (G("(4). 기말 재공품 재고액")["p1"] or 0), "기말 재공품 있음 — 사람 확인"
    has_mfg = "(2). 일반감가상각비" in row   # 제조원가 구간이 있는 회사
    TAXR = "8. 법인세차감전이익" if "8. 법인세차감전이익" in row else "8. 소득세차감전이익"   # 개인 = 소득세
    TAXP = "Ⅷ. 법인세차감전이익" if TAXR.startswith("8. 법인") else "Ⅷ. 소득세 차감전 이익"
    fa = cfg.load("fa_2026.json")["rows"]
    assets = [r for r in fa if r.get("cd_acctit")]
    subs = [r for r in fa if not r.get("cd_acctit")]
    # 사용자 2026-12-17: 대장에 800번대(판관)로 된 생산설비는 제조로. 차량운반구·비품·이름에 '임대'(덕암임대 건물)는 판관 그대로
    # 사용자 2026-12-18: 건물은 대장 구분과 상관없이 전부 판관, 구축물은 전부 제조
    fixed = C.get("dep_fixed", {})
    for r in assets:
        r["ty_cost_org"] = r["ty_cost"]
        if not has_mfg: r["ty_cost"] = "800번대"
        elif r["nm_acctit"] in fixed: r["ty_cost"] = fixed[r["nm_acctit"]]
        elif C.get("move800_to_500") and r["ty_cost"] == "800번대" and r["nm_acctit"] not in C.get("move800_keep_acct", []) \
                and not any(k in r["nm_fixast"] for k in C.get("move800_keep_name", [])):
            r["ty_cost"] = "500번대"
    assert all(r["ty_cost"] == fixed[r["nm_acctit"]] for r in assets if has_mfg and r["nm_acctit"] in fixed)
    print("판관→제조 옮긴 자산", sum(r["ty_cost"] != r["ty_cost_org"] and r["ty_cost"] == "500번대" for r in assets), "개 · 제조→판관",
          sum(r["ty_cost"] != r["ty_cost_org"] and r["ty_cost"] == "800번대" for r in assets), "개")
    sold = [r for r in assets if r.get("da_trananddisuse")]   # 설정 sold_zero(매각 전표에서 상각)에 있는 것만 허용
    assert all(any(str(r["nm_fixast"]).startswith(k) for k in C.get("sold_zero", [])) for r in sold), "양도·폐기 자산 있음(설정 sold_zero 밖) — 사람 확인"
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
    hm, hs = (R("(2). 일반감가상각비") if has_mfg else None), R("4). 감가상각비")
    HDR = re.compile(r"^(\d+\)|\d+\.|\(\d+\)|\d+\))")
    KID = {}
    for h in [x for x in (hm, hs) if x]:
        e = h + 1
        while e < h + 9 and e - 3 < len(names) and not HDR.match(names[e - 3]): e += 1
        KID[h] = range(h + 1, e)
    for h in [x for x in (hm, hs) if x]:
        for r in KID[h]:   # 머리 줄은 위하고 값 있어도 됨(매각 전표 상각 등) — 자산 줄만 비어 있어야
            g = grid[r - 3]; assert not (g["p0"] or g["p1"] or g["p2"]), f"{names[r-3]} 에 위하고 값이 이미 있음"
    SUMD = {h: f"SUM(D{KID[h][0]}:D{KID[h][-1]})" for h in (hm, hs) if h}   # 이번에 더하는 상각(자산 줄 합)
    IJ = int(C.get("ij") or 0)   # 가지급금 인정이자(사람이 준 금액) → 이자수익 결산분개

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
    last = calendar.monthrange(Y, N)[1]
    ws["A1"] = f"{FIRM} {Y}.{N:02d}.{last} (위하고 {datetime.date.today():%Y.%m.%d} 조회)"; ws["A1"].font = Font(bold=True, size=12)
    ws["F1"] = f"기말재고=2025년 말 재고(기초와 같음, 위하고 저장본), 감가상각비=고정자산관리대장 {N}월까지 안분(노란 칸)" + (", 경비구분은 '감가상각 안분' 시트" if has_mfg else ", 전부 판관")
    for c, v in enumerate(["과목", "결산분개", "결산정리사항", "결산금액(합계)", "메모"], 1):
        ws.cell(2, c, v).font = Font(bold=True); ws.cell(2, c).alignment = Alignment(horizontal="center")
    for i, g in enumerate(grid):
        r = 3 + i
        ws.cell(r, 1, g["nm_item"])
        for c, k in ((2, "p0"), (3, "p1"), (4, "p2")):
            v = g.get(k) or 0
            ws.cell(r, c, v if v else None).number_format = "#,##0"
    # 상각 줄 B칸
    for h, cost in [x for x in ((hm, "500번대"), (hs, "800번대")) if x[0]]:
        kids = KID[h]
        for r in kids:
            v = dep.get((cost, names[r - 3]))
            if v:
                ws.cell(r, 2).value = v; ws.cell(r, 2).fill = YEL
                ws.cell(r, 4).value = f"=B{r}"
        h0v = grid[h - 3].get("p2") or 0
        ws.cell(h, 4).value = (f"={h0v}+" if h0v else "=") + SUMD[h]; ws.cell(h, 4).fill = YEL
        ws.cell(h, 5).value = f"고정자산 {cost} {N}월까지 안분" + (" + 위하고에 이미 있는 값(매각 전표 상각 등)" if h0v else "")
    # 위에 걸리는 합계 줄: 위하고 값 ± 상각
    up_m = [n for n in ["7)경  비", "8)당기 총제조비용", "9)당기완성품제조원가", "제품매출원가", "2. 매출원가"] if has_mfg and n in row]
    for n in up_m:
        r = R(n); ws.cell(r, 4).value = f"={G(n)['p2'] or 0}+{SUMD[hm]}"; ws.cell(r, 4).fill = YEL
    if has_mfg: r = R("3. 매출총이익"); ws.cell(r, 4).value = f"={G('3. 매출총이익')['p2'] or 0}-{SUMD[hm]}"; ws.cell(r, 4).fill = YEL
    r = R("4. 판매비와 일반관리비"); ws.cell(r, 4).value = f"={G('4. 판매비와 일반관리비')['p2'] or 0}+{SUMD[hs]}"; ws.cell(r, 4).fill = YEL
    for n in ("5. 영업이익", TAXR):
        r = R(n); ws.cell(r, 4).value = f"={G(n)['p2'] or 0}" + (f"-{SUMD[hm]}" if hm else "") + f"-{SUMD[hs]}" + (f"+B{R('이자수익')}" if IJ and n.startswith("8") else ""); ws.cell(r, 4).fill = YEL
    if IJ:   # 인정이자 → 이자수익 결산분개(B), 위 합계 줄은 위하고 값 + B
        ri = R("이자수익"); ws.cell(ri, 2).value = IJ; ws.cell(ri, 2).fill = YEL; ws.cell(ri, 2).number_format = "#,##0"
        ws.cell(ri, 5).value = C.get("ij_note", "가지급금 인정이자(사람이 준 금액) — 미수수익/이자수익")
        for n in ("1). 이자수익외", "6. 영업외 수익"):   # 세부 줄 D 는 위하고처럼 비워 둠
            r = R(n); ws.cell(r, 4).value = f"={G(n)['p2'] or 0}+B{ri}"; ws.cell(r, 4).fill = YEL
    INV, INV_ROWS = [], set()
    for k in ("의약품", "상품"):
        a0, b0 = f"(1). 기초 {k} 재고액", next((n for n in row if n.endswith(f"기말 {k} 재고액")), None)
        if a0 in row and b0 and not (G(b0)["p1"] or 0) and (G(a0)["p1"] or 0):
            assert not (G(b0)["p0"] or G(b0)["p2"]), f"{b0} 에 위하고 값 있음"
            ra, rb = R(a0), R(b0); INV.append((k, rb, G(a0)["p1"]))
            ws.cell(rb, 3).value = f"=C{ra}"; ws.cell(rb, 3).fill = YEL; ws.cell(rb, 3).number_format = "#,##0"
            ws.cell(rb, 4).value = f"=C{rb}"; ws.cell(rb, 4).fill = YEL; ws.cell(rb, 4).number_format = "#,##0"
            ws.cell(rb, 5).value = "2025년 말 재고 그대로(= 기초, 사용자 2026-12-19)"
            INV_ROWS.add(rb)
            for n, sg in ((f"{k}매출원가", "-"), ("2. 매출원가", "-"), ("3. 매출총이익", "+"), ("5. 영업이익", "+"), (TAXR, "+")):
                if n not in row: continue
                r = R(n); cur = ws.cell(r, 4).value
                ws.cell(r, 4).value = (cur if isinstance(cur, str) and cur.startswith("=") else f"={G(n)['p2'] or 0}") + f"{sg}C{rb}"
                ws.cell(r, 4).fill = YEL; INV_ROWS.add(r)
    INV_AMT = sum(v for _, _, v in INV)
    ws.cell(R(TAXR), 5).value = "위하고 결산금액 − 감가상각비(제조·판관)" + (" + 기말재고" if INV else "")
    # 이익율: 올해 = 세전이익 D ÷ 매출액 D(식), 2025 = read_pl_2025.py 저장본(손익계산서 전기 칸) 세전이익 ÷ 매출액
    pl = cfg.load("pl_2025.json")[0]["body"]
    pg = lambda n: [x for x in pl if x["nm_acctit"].strip() == n]
    ps, pe = pg("Ⅰ. 매출액"), pg(TAXP); assert len(ps) == len(pe) == 1
    rate25 = round(float(pe[0]["mn_btotal2"]) / float(ps[0]["mn_btotal2"]), 4)
    assert abs(rate25 * 100 - float(pe[0]["percent2"])) < 0.01, "2025 이익율 ≠ 위하고 비율 칸"
    re_ = R(TAXR)
    ws.cell(re_, 6, f"{Y}년 이익율({N}월까지)").font = Font(bold=True)
    ws.cell(re_, 7, f"=D{re_}/D{R('1. 매출액')}").number_format = "0.00%"; ws.cell(re_, 7).fill = YEL
    ws.cell(re_ + 1, 6, f"{Y-1}년 이익율").font = Font(bold=True)
    ws.cell(re_ + 1, 7, rate25).number_format = "0.00%"
    ws.cell(re_ + 1, 8, "위하고 손익계산서 전기(2025) 세전이익÷매출액")
    ws.column_dimensions["F"].width = 22; ws.column_dimensions["G"].width = 12
    ws.column_dimensions["A"].width = 34
    for c in "BCD": ws.column_dimensions[c].width = 18
    ws.column_dimensions["E"].width = 34
    cmp_rows, only25 = compare_2025(ws, grid, names, R, pl) if has_mfg and os.path.exists(cfg.p("mfg_2025.json")) else (0, ["(제조 아님 — 손익 비교 칸 생략)"])
    pair, g25, only26g, only25g = compare_grid2025(wb, grid, names, R("1. 매출액")) if os.path.exists(cfg.p("grid_2025.json")) else ({}, [], [], [])
    # 안분 근거 시트
    a = wb.create_sheet("감가상각 안분")
    a.append([f"고정자산관리대장 {Y} 회사계상상각비(연) → 1~{N}월 안분 (올해 취득분 = 취득월~{N}월). 경비구분 규칙: 고정 {fixed or '없음'} · 800번대 생산설비 제조로 {'예' if C.get('move800_to_500') else '아니오'}" + ("" if has_mfg else " · 제조 줄 없음 → 전부 판관")]); a["A1"].font = Font(bold=True)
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
    prev_n = compare_prev(wb, grid) if os.environ.get("AX_PREV") else None
    tmp = OUT + ".tmp.xlsx"; wb.save(tmp); os.replace(tmp, OUT)

    # 재검사: 다시 열어 위하고 값·상각 칸·합계 대조
    b = openpyxl.load_workbook(OUT).active
    bad = []
    edited = {R(n) for n in up_m + (["3. 매출총이익"] if has_mfg else []) + ["4. 판매비와 일반관리비", "5. 영업이익", TAXR] + (["이자수익", "1). 이자수익외", "6. 영업외 수익"] if IJ else [])} | {hm, hs}
    for i, g in enumerate(grid):
        r = 3 + i
        if b.cell(r, 1).value != g["nm_item"]: bad.append(f"{r}행 과목")
        if r not in INV_ROWS and (b.cell(r, 3).value or 0) != (g.get("p1") or 0): bad.append(f"C{r} 위하고와 다름")
        if r not in edited and not ((hm and r in KID[hm]) or r in KID[hs]) and r not in INV_ROWS and (b.cell(r, 4).value or 0) != (g.get("p2") or 0): bad.append(f"D{r} 위하고와 다름")
    for h, cost in [x for x in ((hm, "500번대"), (hs, "800번대")) if x[0]]:
        got = sum(b.cell(r, 2).value or 0 for r in KID[h])
        want = sum(v for (c, _), v in dep.items() if c == cost)
        if got != want: bad.append(f"{cost} 상각 칸 합 다름")
    if sum(dep.values()) != sum(share(x)[3] for x in assets): bad.append("상각 합계")
    if b.cell(re_ + 1, 7).value != rate25 or not str(b.cell(re_, 7).value).startswith("=D"): bad.append("이익율 칸")
    for n, k in (((TAXR, TAXP), ("1. 매출액", "Ⅰ. 매출액")) if cmp_rows else ()):
        if b.cell(R(n), 10).value != int(float(pg(k)[0]["mn_btotal2"])): bad.append(f"2025 {n} 칸")
    cg = openpyxl.load_workbook(OUT)["2025 결산자료입력 비교"] if pair else None
    for n, k in ((("1. 매출액", "Ⅰ. 매출액"), (TAXR, TAXP)) if pair else ()):
        if cg.cell(R(n), 3).value != int(float(pg(k)[0]["mn_btotal2"])): bad.append(f"2025 결산자료입력 {n} ≠ 손익계산서 전기")
    if pair and len(pair) < len(grid) - 3: bad.append(f"2025 줄 맞춤 {len(pair)}/{len(grid)}")
    errs = excel_errors(OUT)
    print(f"2025 비교: {cmp_rows}줄에 값, 2025에만 있는 과목: {only25 or '없음'}")
    print(f"2025 결산자료입력 비교: {len(pair)}줄 맞춤, 2026만 {only26g}, 2025만(값) {only25g}")
    # 올해 이익율 값(식 계산): 위하고 세전 − 상각 ÷ 매출
    rate26 = ((G(TAXR)["p2"] or 0) - sum(dep.values()) + IJ + INV_AMT) / G("1. 매출액")["p2"]
    print(f"이익율 {Y}({N}월까지, 상각 반영) {rate26:.2%} / {Y-1} {rate25:.2%}")
    tm = sum(v for (c, _), v in dep.items() if c == "500번대"); ts = sum(v for (c, _), v in dep.items() if c == "800번대")
    yr = sum(share(x)[0] for x in assets)
    print(f"자산 {len(assets)}개, 연 회사계상상각비 {s.dig(yr)} → {N}월까지 제조 {s.dig(tm)} / 판관 {s.dig(ts)} / 합 {s.dig(tm+ts)}")
    if prev_n is not None: print(f"이전 파일 비교: B·C 입력이 다른 줄 {prev_n}개 (시트 '이전 파일 비교', D 차이는 엑셀 열면 계산)")
    print(f"기말재고(2025년 말 = 기초) 넣은 줄 {[k for k, _, _ in INV] or '없음'}")
    print("[재검사]", bad or "통과", "[엑셀 오류]", errs or "없음")
    print("저장:", OUT)


if __name__ == "__main__":
    main()
