"""아이러브안과 요양급여비·의료급여비 지급내역 → 결산 양식 작성. 양식 시트로 종류를 스스로 판별.

[의료급여비] 양식에 '지급내역 (3)' 이 없으면 의료급여 양식(머리글 2줄, A~AW):
  지급내역 (2)  : O열 끼움·진료년월 숫자로, 진료년월 순(같은 달은 받은 순서), 달마다 '요약' 줄(S~AX SUM,
                  2025 귀속은 주황·그 밖 노랑), 총합계(요약줄 합), 빈 줄, 연도별 'YYYY년' 줄(그해 요약줄 +), 빈 줄, 연도 합계
  지급내역      : 원자료 그대로 + 2줄 아래 R~AW 합계
[요양급여비]

양식(예: ok 요양급여비_1월~8월.xls)의 머리글·서식을 그대로 쓰고 자료만 바꾼다.
  지급내역      : 내려받은 원자료를 받은 순서대로 이어 붙임
  지급내역 (2)  : 지급차수(L) 순 정렬, L 숫자로, 끝에서 3줄 아래 G~BG 합계
  지급내역 (3)  : 가지급(진료년월 0001-00) 빼고, O열 끼움, 진료년월·지급일 순,
                  진료년월마다 노란 '요약' 부분합 줄, 아래 귀속연도별 값·합계·총합계
사용: python -I ilove_yoyang_axtax.py 양식.xls 자료1.xls 자료2.xls ... [--out 결과.xls]
      결과 이름 기본 = 양식 이름의 '_N월~M월' 을 지급일 첫·끝 달로 바꿈, 양식 폴더. 있으면 안 덮어씀
      python -I ilove_yoyang_axtax.py 양식.xls --selftest   (양식의 원자료로 (3)을 다시 만들어 양식과 대조)
금액은 화면에 찍지 않는다. 원본 파일은 건드리지 않는다(결과는 새 파일).
"""
import argparse, os, re, subprocess, sys, tempfile
from copy import copy
from collections import OrderedDict
import openpyxl
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter as L

RAW, S2, S3 = "지급내역", "지급내역 (2)", "지급내역 (3)"
NCOL = 59                # 원자료 열 수 (A~BG)
COL_C, COL_L, COL_YM, COL_PAY = 3, 12, 15, 42   # 업무구분, 지급차수, 진료년월, 지급일자 (원자료 기준)
GAJI = "가지급"


def excel_convert(src, dst, fmt):
    """이 PC 의 엑셀로 src 를 dst 로 다시 저장한다 (fmt 51=.xlsx, 56=.xls). card_cash_match 에서 복사."""
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{src}',0,$true);$w.SaveAs('{dst}',{fmt});$w.Close($false)}}finally{{$x.Quit()}}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=120)
    if not os.path.exists(dst):
        sys.exit(f"엑셀 변환 실패: {os.path.basename(src)} {r.stderr.strip()[:200]}")


def to_xlsx(path, tmp, i):
    if path.lower().endswith(".xlsx"):
        return path
    dst = os.path.join(tmp, f"src{i}.xlsx")
    excel_convert(os.path.abspath(path), dst, 51)
    return dst


def header(ws, hdr=3, ncol=NCOL):
    return [[ws.cell(r, c).value for c in range(1, ncol + 1)] for r in range(1, hdr + 1)]


def read_raw(path, want_header, hdr=3, ncol=NCOL):
    ws = openpyxl.load_workbook(path).worksheets[0]
    if header(ws, hdr, ncol) != want_header:
        sys.exit(f"머리글이 양식과 다름: {os.path.basename(path)}")
    return [[ws.cell(r, c).value for c in range(1, ncol + 1)]
            for r in range(hdr + 1, ws.max_row + 1) if ws.cell(r, 1).value not in (None, "")]


def row_styles(ws, r):
    return {c: copy(ws.cell(r, c)._style) for c in range(1, ws.max_column + 1)}, ws.row_dimensions[r].height


def clear_body(ws, first=4):
    for r in range(first, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell._style = StyleArray()  # 빈 칸 기본 서식
        if r in ws.row_dimensions:
            del ws.row_dimensions[r]


def put(ws, r, style, values=None, level=0):
    st, h = style
    for c, s in st.items():
        ws.cell(r, c)._style = copy(s)
    for c, v in (values or {}).items():
        ws.cell(r, c).value = v
    if h:
        ws.row_dimensions[r].height = h
    ws.row_dimensions[r].outlineLevel = level


def num(v):
    return v if isinstance(v, (int, float)) else 0   # 엑셀 SUM 처럼 글자는 0


def build(tpl_xlsx, rows):
    wb = openpyxl.load_workbook(tpl_xlsx)
    raw, s2, s3 = wb[RAW], wb[S2], wb[S3]
    st_raw = row_styles(raw, 4)
    st2_data, st2_sum = row_styles(s2, 4), row_styles(s2, s2.max_row)
    st3 = {k: row_styles(s3, r) for k, r in
           (("data", 4), ("sub", 5), ("blank", s3.max_row - 1))}
    # 아래쪽 줄(귀속·합계·총합계)은 Q/O 글자로 찾는다
    for r in range(4, s3.max_row + 1):
        q, o = s3.cell(r, 17).value, s3.cell(r, 15).value
        if isinstance(q, str) and q.endswith("귀속"): st3.setdefault("year", row_styles(s3, r))
        if q == "합계": st3["sum"] = row_styles(s3, r)
        if o == "총합계": st3["total"] = row_styles(s3, r)
    for ws in (raw, s2, s3):
        clear_body(ws)

    # 1) 원자료
    for i, row in enumerate(rows):
        put(raw, 4 + i, st_raw, {c + 1: v for c, v in enumerate(row)})

    # 2) 지급차수 순, L 숫자, 합계
    def lnum(row):
        return int(row[COL_L - 1]) if str(row[COL_L - 1]).isdigit() else row[COL_L - 1]
    r2 = sorted(rows, key=lambda x: int(lnum(x)) if isinstance(lnum(x), int) else 0)
    for i, row in enumerate(r2):
        vals = {c + 1: v for c, v in enumerate(row)}
        vals[COL_L] = lnum(row)
        put(s2, 4 + i, st2_data, vals)
    last2 = 3 + len(r2)
    put(s2, last2 + 3, st2_sum, {c: f"=SUM({L(c)}4:{L(c)}{last2})" for c in range(7, NCOL + 1)})

    # 3) 가지급 빼고 진료년월별 부분합
    def c3(c):  # 원자료 열 → (3) 열 (O 끼움)
        return c if c < 15 else c + 1
    body = [x for x in rows if x[COL_C - 1] != GAJI]
    body.sort(key=lambda x: (str(x[COL_YM - 1]), str(x[COL_PAY - 1])))
    groups = OrderedDict()
    for x in body:
        groups.setdefault(str(x[COL_YM - 1]), []).append(x)
    sum_cols = [11] + list(range(20, 61))       # K, T~BH (S 첫 건수열은 양식에도 식 없음)
    r, years = 4, OrderedDict()
    for ym, g in groups.items():
        top = r
        for x in g:
            vals = {c3(c + 1): v for c, v in enumerate(x)}
            vals[COL_L] = lnum(x)
            put(s3, r, st3["data"], vals, level=2)
            y = years.setdefault(ym[:4], {c: 0 for c in range(20, 61)})
            for c in range(20, 61):
                y[c] += num(vals.get(c))
            r += 1
        rng = (lambda c: f"{L(c)}{top}") if top == r - 1 else (lambda c: f"{L(c)}{top}:{L(c)}{r - 1}")  # 양식: 한 줄이면 SUM(K4)
        f = {c: f"=SUM({rng(c)})" for c in sum_cols}
        f[15], f[16] = f"{ym} 요약", f"=SUBTOTAL(9,P{top}:P{r - 1})"
        put(s3, r, st3["sub"], f, level=1)
        r += 1
    s3.auto_filter.ref = f"A1:{L(s3.max_column)}{r}"
    put(s3, r, st3["blank"], level=1); put(s3, r + 1, st3["blank"], level=1)
    yr0 = r + 2
    for i, (y, sums) in enumerate(years.items()):
        put(s3, yr0 + i, st3["year"], {17: f"{y}년 귀속", **sums}, level=1)
    rs = yr0 + max(len(years), 2) + 1           # 양식: 귀속 2줄 + 빈 줄 1 + 합계
    for k in range(yr0 + len(years), rs):
        put(s3, k, st3["blank"], level=1)
    put(s3, rs, st3["sum"], {17: "합계", **{c: f"=SUBTOTAL(9,{L(c)}{yr0}:{L(c)}{rs - 1})" for c in range(20, 61)}}, level=1)
    for k in range(rs + 1, rs + 6):
        put(s3, k, st3["blank"], level=1)
    put(s3, rs + 6, st3["total"], {15: "총합계", 16: f"=SUBTOTAL(9,P2:P{rs + 5})"}, level=1)
    return wb, body, years


def check(wb, rows, body, years):
    """만든 결과를 원자료와 다시 대조. 틀리면 멈춘다."""
    raw, s2, s3 = wb[RAW], wb[S2], wb[S3]
    got_raw = [[raw.cell(r, c).value for c in range(1, NCOL + 1)] for r in range(4, 4 + len(rows))]
    assert got_raw == rows, "지급내역 시트가 원자료와 다름"
    key = lambda x: tuple(str(v) for v in x)
    got2 = [[s2.cell(r, c).value for c in range(1, NCOL + 1)] for r in range(4, 4 + len(rows))]
    assert sorted(map(key, got2)) == sorted(map(key, rows)), "(2) 줄이 원자료와 다름"
    data3 = [r for r in range(4, s3.max_row + 1) if s3.row_dimensions[r].outlineLevel == 2]
    assert len(data3) == len(body) == len([x for x in rows if x[COL_C - 1] != GAJI]), "(3) 줄 수 다름"
    for x in rows:   # 가지급 ⇔ 진료년월 0001-00 (양식 규칙의 전제)
        assert (x[COL_C - 1] == GAJI) == (str(x[COL_YM - 1]) == "0001-00"), "가지급/0001-00 규칙에 안 맞는 줄 있음"
    for c in [11] + list(range(20, 61)):        # (3) 열 합 = 원자료(가지급 제외) 열 합
        rc = c if c < 15 else c - 1
        assert sum(num(s3.cell(r, c).value) for r in data3) == sum(num(x[rc - 1]) for x in body), f"(3) {L(c)}열 합 다름"
        if c >= 20:
            assert sum(y[c] for y in years.values()) == sum(num(s3.cell(r, c).value) for r in data3), f"귀속 {L(c)} 합 다름"


def selftest(tpl_xlsx):
    """양식 자신의 원자료로 (3)을 다시 만들어 양식 (3)과 값·식이 같은지 본다."""
    t = openpyxl.load_workbook(tpl_xlsx)
    rows = [[t[RAW].cell(r, c).value for c in range(1, NCOL + 1)]
            for r in range(4, t[RAW].max_row + 1) if t[RAW].cell(r, 1).value]
    wb, body, years = build(tpl_xlsx, rows)
    check(wb, rows, body, years)
    a, b = t[S3], wb[S3]
    diff = [f"{L(c)}{r}" for r in range(1, max(a.max_row, b.max_row) + 1) for c in range(1, 61)
            if (a.cell(r, c).value or None) != (b.cell(r, c).value or None)
            and not (a.cell(r, c).value in (None, 0) and b.cell(r, c).value in (None, 0))]
    print("자체검사:", "양식 (3)과 같음" if not diff else f"다른 칸 {len(diff)}개: {diff[:20]}")
    return not diff


# ───────── 의료급여비 양식 (시트 2개: '지급내역 (2)' 정리본 + '지급내역' 원자료, 머리글 2줄) ─────────
M_NCOL, M_HDR = 49, 2           # 원자료 A~AW, 자료는 3행부터
M_YM, M_PAY = 15, 9             # 진료년월(O, 'YYYYMM'), 지급일자(I, 'YYYYMMDD')
M_SUM_RAW = range(18, 50)       # 원자료 합계줄 R~AW
M_SUM = range(19, 51)           # 정리본 요약·합계 S~AX (O 끼운 뒤)
ORANGE_YEAR = "2025"            # 양식: 2025 귀속 요약줄은 주황, 그 밖은 노랑


def is_med(tpl_xlsx):
    return S3 not in openpyxl.load_workbook(tpl_xlsx, read_only=True).sheetnames


def build_med(tpl_xlsx, rows):
    wb = openpyxl.load_workbook(tpl_xlsx)
    raw, pr = wb[RAW], wb[S2]
    st_raw = row_styles(raw, M_HDR + 1)
    raw_sum = next(r for r in range(raw.max_row, 0, -1) if isinstance(raw.cell(r, 18).value, str) and raw.cell(r, 18).value.startswith("="))
    st_raw_sum = row_styles(raw, raw_sum)
    st = {"data": row_styles(pr, M_HDR + 1), "blank": row_styles(pr, pr.max_row - 1)}
    for r in range(M_HDR + 1, pr.max_row + 1):
        o, rr = pr.cell(r, 15).value, pr.cell(r, 18).value
        if isinstance(o, str) and o.endswith("요약"):
            st.setdefault("orange" if o.startswith(ORANGE_YEAR) else "yellow", row_styles(pr, r))
        if o == "총합계": st["total"] = row_styles(pr, r)
        if isinstance(rr, str) and rr.endswith("년"): st.setdefault("year", row_styles(pr, r))
    st["ysum"] = row_styles(pr, pr.max_row)
    st.setdefault("orange", st["yellow"]); st.setdefault("yellow", st["orange"])
    freeze, = [pr.freeze_panes]
    for ws in (raw, pr):
        clear_body(ws, M_HDR + 1)

    # 원자료: 받은 순서 그대로 + 2줄 아래 R~AW 합계(양식처럼 빈 줄까지 범위)
    for i, row in enumerate(rows):
        put(raw, M_HDR + 1 + i, st_raw, {c + 1: v for c, v in enumerate(row)})
    last = M_HDR + len(rows)
    put(raw, last + 2, st_raw_sum, {c: f"=SUM({L(c)}{M_HDR + 1}:{L(c)}{last + 1})" for c in M_SUM_RAW})

    # 정리본: O 끼우고 진료년월 숫자로, 진료년월 순(같은 달은 받은 순서), 달마다 요약줄
    groups = OrderedDict()
    for x in sorted(rows, key=lambda x: str(x[M_YM - 1])):
        groups.setdefault(str(x[M_YM - 1]), []).append(x)
    r, subs = M_HDR + 1, OrderedDict()
    for ym, g in groups.items():
        top = r
        for x in g:
            vals = {(c + 1 if c + 1 < 15 else c + 2): v for c, v in enumerate(x)}
            vals[16] = int(x[M_YM - 1]) if str(x[M_YM - 1]).isdigit() else x[M_YM - 1]
            put(pr, r, st["data"], vals, level=2)
            r += 1
        put(pr, r, st["orange" if ym.startswith(ORANGE_YEAR) else "yellow"],
            {15: f"{ym} 요약", **{c: f"=SUM({L(c)}{top}:{L(c)}{r - 1})" for c in M_SUM}}, level=1)
        subs.setdefault(ym[:4], []).append(r)
        r += 1
    allsub = [x for v in subs.values() for x in v]
    put(pr, r, st["total"], {15: "총합계", **{c: "=SUM(" + ",".join(f"{L(c)}{k}" for k in reversed(allsub)) + ")" for c in M_SUM}})
    pr.auto_filter.ref = f"A1:{L(max(M_SUM))}{r}"
    put(pr, r + 1, st["blank"])
    y0 = r + 2
    for i, (y, ks) in enumerate(subs.items()):
        put(pr, y0 + i, st["year"], {18: f"{y}년", **{c: "=SUM(" + "+".join(f"{L(c)}{k}" for k in ks) + ")" for c in M_SUM}})
    ye = y0 + len(subs) - 1
    put(pr, ye + 1, st["blank"])
    put(pr, ye + 2, st["ysum"], {c: f"=SUM({L(c)}{y0}:{L(c)}{ye})" for c in M_SUM})
    pr.freeze_panes = freeze
    return wb, subs


def check_med(wb, rows, subs):
    raw, pr = wb[RAW], wb[S2]
    got = [[raw.cell(r, c).value for c in range(1, M_NCOL + 1)] for r in range(M_HDR + 1, M_HDR + 1 + len(rows))]
    assert got == rows, "지급내역 시트가 원자료와 다름"
    data = [r for r in range(M_HDR + 1, pr.max_row + 1) if pr.row_dimensions[r].outlineLevel == 2]
    assert len(data) == len(rows), "정리본 줄 수 다름"
    back = sorted(tuple(str(pr.cell(r, c).value) for c in range(1, M_NCOL + 2) if c != 15) for r in data)
    assert back == sorted(tuple(map(str, x)) for x in rows), "정리본 줄이 원자료와 다름"
    for r in data:   # 요약줄 바로 위까지 같은 진료년월인지
        assert pr.cell(r, 16).value is not None
    assert sorted(subs) == sorted({str(x[M_YM - 1])[:4] for x in rows}), "귀속 연도 빠짐"


def selftest_med(tpl_xlsx):
    """양식 원자료로 정리본을 다시 만들어 양식과 대조. 양식의 손 수정 칸(P열 SUBTOTAL/빈칸, AY열)은 빼고 본다."""
    t = openpyxl.load_workbook(tpl_xlsx)
    rows = [[t[RAW].cell(r, c).value for c in range(1, M_NCOL + 1)]
            for r in range(M_HDR + 1, t[RAW].max_row + 1) if t[RAW].cell(r, 1).value]
    wb, subs = build_med(tpl_xlsx, rows)
    check_med(wb, rows, subs)
    diff = []
    for name, ncol, skip in ((S2, 51, (16, 51)), (RAW, M_NCOL, ())):
        a, b = t[name], wb[name]
        diff += [f"{name}!{L(c)}{r}" for r in range(1, max(a.max_row, b.max_row) + 1) for c in range(1, ncol + 1)
                 if c not in skip and str(a.cell(r, c).value or "").strip() != str(b.cell(r, c).value or "").strip()
                 and not (a.cell(r, c).value in (None, 0, "") and b.cell(r, c).value in (None, 0, ""))]
    print("자체검사(의료):", "양식과 같음" if not diff else f"다른 칸 {len(diff)}개: {diff[:20]}")
    return not diff


def recheck(out, rows, med, tmp):
    """저장한 .xls 를 엑셀로 다시 열어 계산시킨 값으로, 받은 자료와 처음부터 다시 대조한다. 틀린 칸 목록을 돌려준다."""
    x = os.path.join(tmp, "recheck.xlsx")
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{os.path.abspath(out)}',0,$true);$x.CalculateFull();$w.SaveAs('{x}',51);$w.Close($false)}}finally{{$x.Quit()}}")
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=120)
    if not os.path.exists(x):
        return ["저장 파일을 다시 열지 못함"]
    v = openpyxl.load_workbook(x, data_only=True)
    lv = openpyxl.load_workbook(x)
    err = []
    blank = lambda r: [None if c == "" else c for c in r]
    hdr, ncol = (M_HDR, M_NCOL) if med else (3, NCOL)
    raw = v[RAW]
    got = [[raw.cell(r, c).value for c in range(1, ncol + 1)] for r in range(hdr + 1, hdr + 1 + len(rows))]
    if [blank(r) for r in got] != [blank(r) for r in rows]:
        err.append("지급내역(원자료) 시트 값이 받은 자료와 다름")
    ym_col = M_YM if med else COL_YM

    def src_sum(c_src, cond):
        return sum(num(x[c_src - 1]) for x in rows if cond(x))

    if med:
        ws, wl = v[S2], lv[S2]
        cols = [(c, c - 1) for c in M_SUM]                     # (정리본 열, 원자료 열)
        body = rows
        sr = max(r for r in range(1, raw.max_row + 1) if raw.cell(r, 18).value is not None and r > hdr + len(rows))
        for c in M_SUM_RAW:
            if num(raw.cell(sr, c).value) != src_sum(c, lambda x: True): err.append(f"원자료 합계줄 {L(c)}")
        tot = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 15).value == "총합계"]
        yrs = {str(ws.cell(r, 18).value)[:4]: r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 18).value or "").endswith("년")}
        last = ws.max_row
        for c, sc in cols:
            allsum = src_sum(sc, lambda x: True)
            if not tot or num(ws.cell(tot[0], c).value) != allsum: err.append(f"총합계 {L(c)}")
            if num(ws.cell(last, c).value) != allsum: err.append(f"연도 합계줄 {L(c)}")
            for y, r in yrs.items():
                if num(ws.cell(r, c).value) != src_sum(sc, lambda x: str(x[ym_col - 1]).startswith(y)): err.append(f"{y}년 줄 {L(c)}")
    else:
        s2 = v[S2]
        last2 = 3 + len(rows)
        for c in range(7, NCOL + 1):
            if c != COL_L and num(s2.cell(last2 + 3, c).value) != src_sum(c, lambda x: True): err.append(f"(2) 합계줄 {L(c)}")
        ws, wl = v[S3], lv[S3]
        cols = [(11, 11)] + [(c, c - 1) for c in range(20, 61)]
        body = [x for x in rows if x[COL_C - 1] != GAJI]
        yrs = {str(ws.cell(r, 17).value)[:4]: r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 17).value or "").endswith("귀속")}
        hap = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 17).value == "합계"]
        for c, sc in cols[1:]:
            for y, r in yrs.items():
                if num(ws.cell(r, c).value) != sum(num(x[sc - 1]) for x in body if str(x[ym_col - 1]).startswith(y)): err.append(f"{y}년 귀속 {L(c)}")
            if not hap or num(ws.cell(hap[0], c).value) != sum(num(x[sc - 1]) for x in body): err.append(f"합계줄 {L(c)}")
    # 달별 요약줄 = 그 달 받은 자료 합, 자료줄 수 = 받은 자료 수
    data = [r for r in range(1, ws.max_row + 1) if wl.row_dimensions[r].outlineLevel == 2]
    if len(data) != len(body): err.append(f"정리본 자료줄 수 {len(data)} ≠ {len(body)}")
    norm = lambda vals: tuple("" if x is None else str(x) for x in vals)
    back = sorted(norm(ws.cell(r, c).value for c in range(1, ncol + 2) if c != 15) for r in data)  # O 끼운 열 빼고 원자료 모양으로
    if back != sorted(norm(x) for x in body):
        err.append("정리본 자료줄 글자·숫자가 받은 자료와 다름")
    subs = [r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 15).value or "").endswith("요약")]
    if sorted(str(ws.cell(r, 15).value)[:-3] for r in subs) != sorted({str(x[ym_col - 1]) for x in body}):
        err.append("요약줄 달 목록이 자료와 다름")
    for r in subs:
        ym = str(ws.cell(r, 15).value)[:-3]
        for c, sc in cols:
            if num(ws.cell(r, c).value) != sum(num(x[sc - 1]) for x in body if str(x[ym_col - 1]) == ym):
                err.append(f"{ym} 요약 {L(c)}")
    return err


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template")
    ap.add_argument("sources", nargs="*")
    ap.add_argument("--out")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--verify", action="store_true", help="만들지 않고 --out 의 기존 결과만 다시 대조")
    ap.add_argument("--outdir", help="결과 폴더 (이름은 자동)")
    ap.add_argument("--reuse", action="store_true", help="같은 이름 결과가 있으면 재검사해서 맞으면 그대로 씀")
    a = ap.parse_args()
    tmp = tempfile.mkdtemp(prefix="yoyang_")
    tpl = to_xlsx(a.template, tmp, 0)
    med = is_med(tpl)
    hdr, ncol, pay = (M_HDR, M_NCOL, M_PAY) if med else (3, NCOL, COL_PAY)
    if a.selftest:
        sys.exit(0 if (selftest_med(tpl) if med else selftest(tpl)) else 1)
    if not a.sources:
        sys.exit("자료 파일을 주세요")
    want = header(openpyxl.load_workbook(tpl)[RAW], hdr, ncol)
    rows = []
    for i, s in enumerate(a.sources, 1):
        part = read_raw(to_xlsx(s, tmp, i), want, hdr, ncol)
        print(f"{os.path.basename(s)}: {len(part)}줄")
        rows += part
    dup = len(rows) - len({tuple(map(str, x)) for x in rows})
    if dup:
        sys.exit(f"같은 줄이 {dup}개 겹침 — 자료 파일이 겹치는지 확인")
    if a.verify:
        err = recheck(a.out, rows, med, tmp)
        print("재검사:", "모두 맞음" if not err else f"틀린 곳 {len(err)}개: {err[:30]}")
        sys.exit(1 if err else 0)
    if med:
        wb, subs = build_med(tpl, rows)
        check_med(wb, rows, subs)
        summary = f"원자료 {len(rows)}줄, 진료년월 {len({str(x[M_YM - 1]) for x in rows})}개, 귀속 {list(subs)}"
    else:
        wb, body, years = build(tpl, rows)
        check(wb, rows, body, years)
        summary = (f"원자료 {len(rows)}줄, (3) {len(body)}줄(가지급 {len(rows) - len(body)}줄 제외), "
                   f"진료년월 {len({str(r[COL_YM - 1]) for r in body})}개, 귀속 {list(years)}")
    pays = sorted(str(x[pay - 1]).replace("-", "") for x in rows)
    name = re.sub(r"_\d+월~\d+월", f"_{int(pays[0][4:6])}월~{int(pays[-1][4:6])}월", os.path.basename(a.template))
    out = a.out or os.path.join(a.outdir or os.path.dirname(os.path.abspath(a.template)), name)
    if a.reuse and os.path.exists(out) and os.path.abspath(out) != os.path.abspath(a.template):
        err = recheck(out, rows, med, tmp)
        if err:
            sys.exit(f"있던 결과가 자료와 다름 {len(err)}곳: {err[:10]} — 지우거나 이름 바꾼 뒤 다시")
        print("있던 결과 재검사 통과 → 그대로 씀")
        print("결과파일=" + out)
        return
    if os.path.abspath(out) == os.path.abspath(a.template) or os.path.exists(out):
        sys.exit(f"이미 있는 파일이라 덮어쓰지 않음: {out}")
    x = os.path.join(tmp, "out.xlsx")
    wb.save(x)
    excel_convert(x, os.path.abspath(out), 56)
    print(summary)
    err = recheck(out, rows, med, tmp)   # 저장본을 엑셀로 다시 계산해 받은 자료와 대조 (항상)
    if err:
        bad = out[:-4] + "_오류확인필요.xls"
        os.replace(out, bad)
        sys.exit(f"저장 후 재검사에서 틀린 곳 {len(err)}개: {err[:30]} → 파일 이름을 바꿔 둠: {bad}")
    print("저장 후 재검사 통과(엑셀 재계산 값 = 받은 자료), 저장:", out)
    print("결과파일=" + out)


if __name__ == "__main__":
    main()
