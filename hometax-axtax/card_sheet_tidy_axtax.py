"""월별 카드사·현금영수증 매출내역 엑셀을 같은 모양으로 정리한다 (타이틀·합계줄·한 장 인쇄, .xls 저장).

python -I card_sheet_tidy_axtax.py "바탕화면\\10월 대광" --firm "(주)대광건화" --ym 2026-10
- 원본은 건드리지 않고 폴더\\정리\\ 에 같은 이름 .xls 로 저장 (있으면 안 덮어씀, --force 로 덮어씀)
- '세금계산서' 가 들어간 파일은 요약표라 모양은 두고 한 장 인쇄만 맞춘다
- 저장 뒤 다시 열어 원본 합계줄·세금계산서 요약표와 대조한다 (금액은 출력하지 않음)
- --wehago: 위하고 매입매출장 그 달 매출 카드(카드사별)·현금, 매입(세금계산서 내역 항목별)과 대조, 다르면 차이 줄 날짜를 찾음
- 엑셀은 단계마다 한 번만 띄운다 (excel_batch) — 파일마다 띄우던 v1(debug_explore) 보다 빠름
"""
import argparse, itertools, os, re, subprocess, sys, tempfile, shutil, time
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FONT = "맑은 고딕"
SUM_KEYS = ("액", "수수료", "부가", "봉사료", "입금", "건수", "공급가액", "포인트", "제휴", "할인", "무이자", "원천", "결제", "세액")
STOP = ("합계", "합 계", "분기", "이하 여백", "총 ")
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


class Fail(Exception):
    pass


# 정해진 거래처: 폴더 이름 규칙·상호·프린터 (부가세 명령용)
PRESETS = {"대광건화": {"folder": os.path.join(os.path.expanduser("~"), "Desktop", "{m}월 대광"), "firm": "(주)대광건화",
                       "printer": "Samsung M263x_M284x Series",
                       "skip": ("기업카드",)}}   # 국민·하나 기업카드 = 회사 카드 사용 명세서, 매출 아님 (사용자 2026-12-08)


def excel_batch(jobs):
    """엑셀을 한 번만 띄워 여러 일을 한다. jobs = [(src, dst, fmt)] (fmt 51=.xlsx, 56=.xls) 또는 [(src, None, '프린터')]."""
    if not jobs:
        return
    q = lambda v: "'" + str(v).replace("'", "''") + "'"
    lines = ["$ErrorActionPreference='Stop'", "$x=New-Object -ComObject Excel.Application", "$x.DisplayAlerts=$false", "try{"]
    for src, dst, how in jobs:
        lines.append(f"$w=$x.Workbooks.Open({q(src)},0,$true)")
        if dst:
            lines.append(f"$w.SaveAs({q(dst)},{how})")
        else:
            lines.append(f"$w.Worksheets(1).PrintOut([Type]::Missing,[Type]::Missing,1,$false,{q(how)})")
        lines.append("$w.Close($false)")
    lines.append("}finally{$x.Quit()}")
    fd, ps1 = tempfile.mkstemp(suffix=".ps1")
    os.close(fd)
    try:
        open(ps1, "w", encoding="utf-8-sig").write("\n".join(lines))   # BOM 없으면 한글 경로가 깨짐
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1],
                           capture_output=True, text=True, encoding="cp949", errors="replace", timeout=60 + 20 * len(jobs))
    finally:
        os.remove(ps1)
    bad = [os.path.basename(src) for src, dst, _ in jobs if dst and not os.path.exists(dst)]
    if bad or r.returncode:
        raise Fail(f"엑셀 작업 실패: {bad} {r.stderr.strip()[:300]}")


def txt(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v not in (None, "") else ""


def to_num(v):
    """'4,309,500원' 같은 글자 숫자를 숫자로. 아니면 그대로."""
    if isinstance(v, str) and re.fullmatch(r"-?[\d,]+(\.\d+)?[원건]?", v.strip()):
        s = v.strip().rstrip("원건").replace(",", "")
        return float(s) if "." in s else int(s)
    return v


def is_sum_col(h):
    if any(k in h for k in ("율", "할부", "일자", "개월")) or h.endswith("일") or h.endswith("일)"):
        return False
    return any(k in h for k in SUM_KEYS)


def find_header(ws):
    """'승인번호'·'매출금액' 류 낱말이 셋 이상 있는 첫 줄 = 머리줄. 다음 줄이 글자뿐이면 2줄 머리."""
    for r in range(1, min(ws.max_row, 40) + 1):
        vals = [txt(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        hits = sum(1 for v in vals if v and any(k in v for k in ("일", "금액", "번호", "건수", "구분", "수수료", "액")))
        # 요약칸(매출금액·수수료만 있는 줄)은 빼려고 날짜·번호 칸이 있는 줄만
        if hits >= 3 and any(("일" in v or "번호" in v or v == "해당월") for v in vals if v) and not any(re.fullmatch(r"[\d,\-./: ]+", v) for v in vals if v):
            nxt = [ws.cell(r + 1, c).value for c in range(1, ws.max_column + 1)]
            two = all(not isinstance(v, (int, float)) and not re.fullmatch(r"[\d,\-./: ]+", txt(v)) for v in nxt if txt(v)) \
                and any(txt(v) for v in nxt)
            return r, (r + 1 if two else r)
    raise Fail("머리줄을 못 찾음")


def read_table(ws):
    """(머리, 자료줄들, 원본합계줄{머리:값}, 덧붙일 원본 줄들)"""
    merged = {}
    for m in ws.merged_cells.ranges:
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                merged[(r, c)] = (m.min_row, m.min_col)
    h1, h2 = find_header(ws)
    heads = []
    for c in range(1, ws.max_column + 1):
        parts = []
        for r in range(h1, h2 + 1):
            rr, cc = merged.get((r, c), (r, c))
            t = txt(ws.cell(rr, cc).value)
            if t and t not in parts:
                parts.append(t)
        heads.append(" ".join(parts))
    rows, total, extra = [], None, []
    for r in range(h2 + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if not any(txt(v) for v in vals):
            continue
        first = next(txt(v) for v in vals if txt(v))
        if first == "소계":  # BC 월 요약표(2026-11): 국내·국외 소계는 자료 줄과 같은 값이라 뺀다
            continue
        if any(s in first for s in STOP):  # '월 합 계' 처럼 앞에 글자가 붙은 합계줄도
            if first.startswith("이하 여백"):
                break
            if total is None and "분기" not in first:
                total = vals
            else:
                extra.append(vals)  # 4/4분기 합 같은 줄은 원본값 그대로 아래에 붙임
            continue
        if total is not None:
            break
        rows.append([to_num(v) for v in vals])
    # 머리가 비었거나, 자료가 없고 왼쪽 칸과 머리가 같은(병합 꼬리) 칸은 뺀다
    keep = []
    for c, h in enumerate(heads):
        data = any(txt(r[c]) for r in rows)
        if not h or (not data and keep and heads[keep[-1]] == h):
            continue
        keep.append(c)
    pick = lambda vals: [to_num(vals[c]) for c in keep]
    return ([heads[c] for c in keep], [pick(r) for r in rows],
            pick(total) if total else None, [pick(e) for e in extra])


def width_of(v):
    s = txt(v) if not isinstance(v, (int, float)) else f"{v:,}"
    return sum(2 if ord(ch) > 0x2E80 else 1 for ch in s)


def page_one(ws, landscape):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def build(src_xlsx, out_xlsx, title):
    ws0 = openpyxl.load_workbook(src_xlsx).worksheets[0]
    heads, rows, total, extra = read_table(ws0)
    n = len(heads)
    sums = [is_sum_col(h) for h in heads]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = ws0.title[:31]
    ws.cell(1, 1, title).font = Font(name=FONT, size=14, bold=True)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    hr = 3
    for c, h in enumerate(heads, 1):
        x = ws.cell(hr, c, h)
        x.font = Font(name=FONT, size=10, bold=True)
        x.fill = PatternFill("solid", fgColor="D9D9D9")
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        x.border = BOX
    for i, r in enumerate(rows, hr + 1):
        for c, v in enumerate(r, 1):
            x = ws.cell(i, c, v)
            x.font = Font(name=FONT, size=10)
            x.border = BOX
            if isinstance(v, (int, float)):
                x.number_format = "#,##0" if sums[c - 1] else "0"
    first, last = hr + 1, hr + len(rows)
    tr = last + 1
    ws.cell(tr, 1, "합계")
    for c in range(1, n + 1):
        x = ws.cell(tr, c)
        if c > 1 and sums[c - 1]:
            x.value = f"=SUM({x.column_letter}{first}:{x.column_letter}{last})"
            x.number_format = "#,##0"
        x.font = Font(name=FONT, size=10, bold=True)
        x.fill = PatternFill("solid", fgColor="FFF2CC")
        x.border = BOX
        x.alignment = Alignment(horizontal="center") if c == 1 else Alignment()
    for j, e in enumerate(extra, tr + 1):
        for c, v in enumerate(e, 1):
            x = ws.cell(j, c, v)
            x.font = Font(name=FONT, size=10)
            x.border = BOX
            if isinstance(v, (int, float)):
                x.number_format = "#,##0"
    for c in range(1, n + 1):
        w = max([width_of(heads[c - 1]) // 2 + 2] + [width_of(r[c - 1]) for r in rows]) + 2
        ws.column_dimensions[ws.cell(hr, c).column_letter].width = min(max(w, 6), 30)
    ws.row_dimensions[hr].height = 30
    ws.print_title_rows = f"{hr}:{hr}"
    page_one(ws, landscape=n > 8)
    wb.save(out_xlsx)
    return heads, sums, rows, total


def recheck(back_xlsx, heads, sums, rows, total):
    """저장본(.xls 를 다시 .xlsx 로 바꾼 것)의 줄 수·머리·합계를 원본(자료줄 합·원본 합계줄)과 맞춘다."""
    ws = openpyxl.load_workbook(back_xlsx, data_only=True).worksheets[0]
    hr = 3
    got_rows = 0
    r = hr + 1
    while txt(ws.cell(r, 1).value) != "합계":
        got_rows += 1
        r += 1
    errs = []
    if got_rows != len(rows):
        errs.append(f"줄 수 {got_rows} ≠ 원본 {len(rows)}")
    if [txt(ws.cell(hr, c).value) for c in range(1, len(heads) + 1)] != heads:
        errs.append("머리줄 다름")
    out = {}
    for c, (h, s) in enumerate(zip(heads, sums), 1):
        if not s:
            continue
        got = ws.cell(r, c).value or 0
        mine = sum(x[c - 1] for x in rows if isinstance(x[c - 1], (int, float)))
        if round(got) != round(mine):
            errs.append(f"[{h}] 저장본 합계 ≠ 자료줄 합")
        if total and isinstance(total[c - 1], (int, float)) and round(total[c - 1]) != round(got):
            errs.append(f"[{h}] 원본 합계줄과 다름")
        out[h] = got
    fit = (bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage),
           ws.page_setup.fitToWidth in (None, 1), ws.page_setup.fitToHeight in (None, 1))
    if fit != (True, True, True):
        errs.append(f"인쇄 1장 맞춤 안 됨 {fit}")
    return errs, out


def tidy_summary(src_xlsx, out_xlsx):
    wb = openpyxl.load_workbook(src_xlsx)
    ws = wb.worksheets[0]
    page_one(ws, landscape=True)
    ws.print_area = ws.dimensions
    wb.save(out_xlsx)


def read_summary(src_xlsx):
    """세금계산서 내역 요약표 → 카드 칸 {카드: (건수, 금액)}, 현금 칸, 매입 항목 [(이름, 금액)], 매입총액 (계산값)."""
    ws = openpyxl.load_workbook(src_xlsx, data_only=True).worksheets[0]
    cards, items, ptotal = {}, [], None
    for r in range(1, ws.max_row + 1):
        name = re.sub(r"\s", "", txt(ws.cell(r, 2).value))
        if name in ("BC", "KB", "삼성", "신한", "롯데", "하나", "현대"):
            cards[name] = (ws.cell(r, 3).value, ws.cell(r, 4).value)
        if txt(ws.cell(r, 6).value) == "사업자":
            cards["현금영수증"] = (ws.cell(r, 7).value, ws.cell(r, 9).value, ws.cell(r, 10).value)
        if name == "매입총액":
            ptotal = ws.cell(r, 3).value
        elif ptotal is None and name and name not in cards and name != "카드":
            amt = sum(v for v in (ws.cell(r, 3).value, ws.cell(r, 4).value) if isinstance(v, (int, float)))
            if amt:
                items.append((name, round(amt)))   # 매입총액 = SUM(C:D) 라서 C+D
    return {"cards": cards, "items": items, "ptotal": ptotal}


def sale_amount(got):
    """합계 칸들 중 '매출금액' 칸 (삼성은 해외 포함 '총 결제금액' 먼저)."""
    for want in (lambda h: "총" in h and ("결제" in h or "매출액" in h),   # BC 월 요약표 = '총 매출액'(VAT 포함)
                 lambda h: ("매출" in h or "결제" in h or "총금액" in h or "매입금액" in h) and "건수" not in h
                 and ("금액" in h or "매출액" in h)):
        h = next((h for h in got if want(h)), None)
        if h:
            return h, got[h]
    return None, None


def sale_count(got, rows):
    h = next((h for h in got if "건수" in h and "해외" not in h and "국내" not in h), None)
    return got[h] if h else len(rows)


def find_subset(lines, target, most=4):
    """lines 중 mn_sum 합이 target 인 가장 작은 묶음 (없으면 None). 차이 나는 줄을 찾는 데 쓴다."""
    amts = [round(r.get("mn_sum") or 0) for r in lines]
    for k in range(1, min(most, len(lines)) + 1):
        for c in itertools.combinations(range(len(lines)), k):
            if sum(amts[i] for i in c) == target:
                return [lines[i] for i in c]
    return None


def diff_word(d, who="파일"):
    return "같음" if d == 0 else f"다름 (차이 {len(str(abs(d)))}자리, {who}이 {'많음' if d > 0 else '적음'})"


def match_purchase(items, plines):
    """세금계산서 내역 매입 항목 ↔ 위하고 매입 줄: 한 줄 금액 → 같은 거래처 합 → 4줄 이하 묶음 순으로 맞춘다."""
    left, out = list(plines), []
    for name, amt in items:
        hit = next(([r] for r in left if round(r.get("mn_sum") or 0) == amt), None)
        if not hit:
            by = {}
            for r in left:
                by.setdefault(r.get("nm_trade"), []).append(r)
            hit = next((v for v in by.values() if sum(round(r.get("mn_sum") or 0) for r in v) == amt), None)
        if not hit:
            hit = find_subset(left, amt)
        if hit:
            left = [r for r in left if all(r is not h for h in hit)]
        out.append((name, amt, hit))
    return out, left


def wehago_match(firm, ym, sales, summary, outdir, tmp):
    """위하고 매입매출장 그 달: 매출 카드(17·18·19, 카드사별)·현금(22·23·24), 매입(세금계산서 내역 항목별).
    읽기는 wehago_card_cash_match_axtax.query_wehago 그대로 (상세 합 = 월계 검증 포함). 금액은 파일에만.
    돌려줌: (임시 xlsx, 저장할 .xls 경로)"""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # python -I 는 스크립트 폴더를 안 넣음
    import wehago_card_cash_match_axtax as wm
    from playwright.sync_api import sync_playwright
    cfg = wm.load_config()[0]
    names = wm.name_to_biz(cfg["list"])
    key = re.sub(r"\(주\)|주식회사|\s", "", firm)
    bizs = sorted({b for n, bs in names.items() if re.sub(r"\(주\)|주식회사|\s", "", n) == key for b in bs})
    if len(bizs) != 1:
        raise Fail(f"명단에서 '{firm}' 사업자번호를 하나로 못 정함 ({len(bizs)}개)")
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(wm.CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise Fail(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        try:
            rows, post = wm.query_wehago(ctx, mains[0], bizs[0])
        except wm.Fail as e:
            raise Fail(str(e))
    if post.get("ym_insa") != ym[:4]:
        raise Fail(f"SmartA 회계연도({post.get('ym_insa')})가 {ym[:4]} 이 아님 — 사람이 기수를 바꾼 뒤 다시")
    if wm.month_of(post.get("dm_fndend", "")[:6]) < ym:
        raise Fail(f"위하고 조회기간이 {post.get('dm_fndend')} 까지라 {ym} 이 빠짐")
    try:
        wh = wm.sum_wehago(rows, [ym])
    except wm.Fail as e:
        raise Fail(str(e))
    det = [r for r in rows if r.get("ty_col") is None and wm.month_of(r.get("dm_gubun")) == ym]
    by_type = {}
    for r in det:
        k = ("매출" if r.get("ty_mth") == 1 else "매입", r.get("ty_mth2"))
        c, s_ = by_type.get(k, (0, 0))
        by_type[k] = (c + 1, s_ + round(r.get("mn_sum") or 0))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "위하고대조"
    ws.append([f"{firm} {ym} 부가세 자료 ↔ 위하고 매입매출장 대조 ({time.strftime('%Y-%m-%d %H:%M')})"])
    ws["A1"].font = Font(name=FONT, size=14, bold=True)
    print("--- 위하고 매입매출장 대조 ---")

    # 1) 매출 카드: 카드사별
    alias = {"BC": "비씨|BC", "KB": "국민|KB", "하나": "하나|외환"}
    wcard = [r for r in det if r.get("ty_mth") == 1 and r.get("ty_mth2") in wm.CARD_TYPES]
    ws.append([])
    ws.append(["매출 카드사별", "파일 건수", "파일 매출금액", "위하고 줄 수", "위하고 금액", "차이(파일-위하고)", "차이 나는 위하고 줄(날짜)"])
    used, card_sum = set(), 0
    for k, (cnt, (h, amt)) in sales.items():
        if k == "현금영수증":
            continue
        mine = [r for r in wcard if re.search(alias.get(k, k), r.get("nm_ctrade") or "", re.I)]
        used |= {id(r) for r in mine}
        wsum = sum(round(r.get("mn_sum") or 0) for r in mine)
        d = round(amt or 0) - wsum
        card_sum += round(amt or 0)
        why = ""
        if d < 0:   # 위하고에만 있는 줄: 그 카드사 위하고 줄 중 합이 차이와 같은 묶음
            extra = find_subset(mine, -d)
            why = ("위하고에만 있음: " + ", ".join(str(r.get("da_date")) for r in extra)) if extra else \
                "묶음 못 찾음 — 위하고 날짜: " + ", ".join(sorted(str(r.get("da_date")) for r in mine))
        elif d > 0:
            why = "파일 쪽이 많음 — 위하고 날짜: " + ", ".join(sorted(str(r.get("da_date")) for r in mine))
        ws.append([k, cnt, amt, len(mine), wsum, d, why])
        print(f"  카드 {k}: {diff_word(d)}" + (f"  → {why[:90]}" if why else ""))   # why 에는 날짜만, 금액 없음
    left = [r for r in wcard if id(r) not in used]
    if left:
        ws.append(["(카드사 파일 없는 위하고 거래처)", None, None, len(left), sum(round(r.get("mn_sum") or 0) for r in left), None,
                   ", ".join(sorted({r.get("nm_ctrade") or "?" for r in left}))])
        print(f"  카드사 파일 없는 위하고 카드 줄 {len(left)}개: {sorted({r.get('nm_ctrade') or '?' for r in left})}")
    d = card_sum - wh["card"][ym]
    ws.append(["카드 합계 (위하고 17·18·19)", None, card_sum, len(wcard), wh["card"][ym], d, ""])
    print(f"  카드 합계: {diff_word(d)}")

    # 2) 매출 현금영수증
    cash = round(sales["현금영수증"][1][1] or 0) if "현금영수증" in sales else None
    ws.append([])
    ws.append(["매출 현금영수증 (총금액 ↔ 위하고 22·23·24)", None, cash, None, wh["cash"][ym],
               None if cash is None else cash - wh["cash"][ym]])
    print(f"  현금영수증: {'파일 없음' if cash is None else diff_word(cash - wh['cash'][ym])}")

    # 3) 매입: 세금계산서 내역 항목 ↔ 위하고 매입 줄
    plines = [r for r in det if r.get("ty_mth") == 2]
    if summary and summary["items"]:
        ws.append([])
        ws.append(["매입 (세금계산서 내역)", "파일 금액", "", "위하고 줄 수", "위하고 금액", "차이", "위하고 거래처"])
        res, rest = match_purchase(summary["items"], plines)
        for name, amt, hit in res:
            ws.append([name, amt, "", len(hit or []), sum(round(r.get("mn_sum") or 0) for r in hit or []) if hit else None,
                       0 if hit else None, ", ".join(sorted({r.get("nm_trade") or "?" for r in hit})) if hit else "못 찾음"])
        for r in rest:
            ws.append(["(내역에 없는 위하고 매입 줄)", None, "", 1, round(r.get("mn_sum") or 0), None,
                       f"{r.get('nm_trade')} {r.get('da_date')}"])
        psum = sum(round(r.get("mn_sum") or 0) for r in plines)
        pt = round(summary["ptotal"] or 0)
        ws.append(["매입총액 ↔ 위하고 매입 합계", pt, "", len(plines), psum, pt - psum, ""])
        miss = [n for n, _, h in res if not h]
        print(f"  매입총액: {diff_word(pt - psum)} · 항목 {len(res)}개 중 맞춘 것 {len(res) - len(miss)}개"
              f"{' (못 찾음: ' + ', '.join(miss) + ')' if miss else ''} · 내역에 없는 위하고 매입 줄 {len(rest)}개")

    ws.append([])
    ws.append(["위하고 그 달 유형별", "유형번호", "", "줄 수", "합계"])
    for (t, n), (c, s_) in sorted(by_type.items(), key=lambda kv: (kv[0][0], kv[0][1] or 0)):
        ws.append([t, n, "", c, s_])
    for row in ws.iter_rows(min_row=2):
        for x in row:
            x.font = Font(name=FONT, size=10, bold=x.column == 1 and str(x.value or "").startswith(("매출", "매입", "위하고", "카드 합계")))
            if isinstance(x.value, (int, float)) and x.column > 1:
                x.number_format = "#,##0"
    for col_, w in zip("ABCDEFG", (40, 12, 16, 11, 16, 16, 50)):
        ws.column_dimensions[col_].width = w
    page_one(ws, landscape=True)
    o = os.path.join(tmp, "wh.xlsx")
    wb.save(o)
    print(f"  위하고 그 달 유형 {len(by_type)}가지: {sorted(f'{t}{n}' for t, n in by_type)}")
    return o, os.path.join(outdir, f"{ym[2:4]}{int(ym[5:])}월 위하고대조.xls")


def selftest():
    a = [{"mn_sum": 100, "nm_trade": "A"}, {"mn_sum": 50, "nm_trade": "B"}, {"mn_sum": 30, "nm_trade": "B"}, {"mn_sum": 7, "nm_trade": "C"}]
    assert find_subset(a, 57) == [a[1], a[3]]
    res, rest = match_purchase([("갑", 100), ("을", 80), ("병", 9)], a)
    assert [len(h or []) for _, _, h in res] == [1, 2, 0] and rest == [a[3]], (res, rest)
    assert to_num("4,309,500원") == 4309500 and to_num("11건") == 11 and is_sum_col("매출액(원)") and not is_sum_col("입금예정일") and not is_sum_col("수수료율")
    print("selftest 통과")


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument("folder", nargs="?")
    ap.add_argument("--preset", choices=sorted(PRESETS), help="정해진 거래처: 폴더·상호·프린터 + --force --wehago")
    ap.add_argument("--firm")
    ap.add_argument("--ym", help="YYYY-MM")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--wehago", action="store_true", help="위하고 매입매출장과 대조 — 9333 크롬 위하고 로그인 필요")
    ap.add_argument("--print", nargs="?", const="", metavar="프린터", help="정리본 인쇄(위하고대조 제외), 이름 생략=preset 프린터")
    ap.add_argument("--open", action="store_true", help="끝나고 위하고대조 파일 열기")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.ym:
        ap.error("--ym 필요")
    y, m = a.ym.split("-")
    printer = a.print
    skip = ()
    if a.preset:
        pr = PRESETS[a.preset]
        skip = pr.get("skip", ())
        a.folder = a.folder or pr["folder"].format(m=int(m))
        a.firm = a.firm or pr["firm"]
        a.force = a.wehago = True
        if printer == "":
            printer = pr["printer"]
    if not (a.folder and a.firm):
        ap.error("폴더와 --firm 이 필요 (또는 --preset)")
    if printer == "":
        ap.error("--print 프린터 이름 필요")
    if not os.path.isdir(a.folder):
        raise Fail(f"폴더 없음: {a.folder}")
    a.folder = os.path.abspath(a.folder)   # 엑셀 SaveAs 는 / 경로를 못 씀
    outdir = os.path.join(a.folder, "정리")
    os.makedirs(outdir, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="cardtidy_")
    files = sorted(f for f in os.listdir(a.folder) if f.lower().endswith((".xls", ".xlsx")) and not f.startswith("~$")
                   and not any(k in f for k in skip)
                   and re.match(rf"^\d*{int(m)}월", f))
    if not files:
        raise Fail(f"{a.folder} 에 '{int(m)}월' 로 시작하는 엑셀이 없음")
    try:
        # 1) 원본 전부 .xlsx 로 (엑셀 한 번)
        srcx = [os.path.join(tmp, f"src{i}.xlsx") for i in range(len(files))]
        excel_batch([(os.path.join(a.folder, f), x, 51) for f, x in zip(files, srcx)])
        # 2) 정리본 만들기
        report, summary, made = [], None, []
        for i, (f, x) in enumerate(zip(files, srcx)):
            base = os.path.splitext(f)[0]
            out_xls = os.path.join(outdir, base + ".xls")
            card = re.sub(r"카드$", "", re.sub(rf"^\d*{int(m)}월\s*", "", base))   # 'BC카드' → 'BC' (요약표 칸 이름)
            save = a.force or not os.path.exists(out_xls)
            o = os.path.join(tmp, f"out{i}.xlsx")
            if "세금계산서" in f:
                summary = read_summary(x)
                if save:
                    tidy_summary(x, o)
                    made.append((o, out_xls, None))
                continue
            if save:
                name = card if "현금" in card else f"{card}카드"
                heads, sums, rows, total = build(x, o, f"{a.firm} {y}년 {int(m)}월 {name} 매출내역")
                made.append((o, out_xls, (card, heads, sums, rows, total)))
            else:   # 저장은 건너뛰고 대조용 값만 원본에서 읽는다
                heads, rows, _, _ = read_table(openpyxl.load_workbook(x).worksheets[0])
                got = {h: sum(r[c] for r in rows if isinstance(r[c], (int, float)))
                       for c, h in enumerate(heads) if is_sum_col(h)}
                report.append((card, rows, got))
                print(f"[저장 건너뜀] {base}.xls 이미 있음 (--force 로 덮어씀)")
        # 3) 정리본 .xls 저장 → 4) 다시 .xlsx 로 되돌려 재검사 (각각 엑셀 한 번)
        for _, out_xls, _ in made:
            if os.path.exists(out_xls):
                os.remove(out_xls)
        excel_batch([(o, out_xls, 56) for o, out_xls, _ in made])
        backs = [(out_xls, os.path.join(tmp, f"back{i}.xlsx")) for i, (_, out_xls, info) in enumerate(made) if info]
        excel_batch([(s, b, 51) for s, b in backs])
        bad = 0
        for (o, out_xls, info), in_back in zip([mm for mm in made if mm[2]], backs):
            card, heads, sums, rows, total = info
            errs, got = recheck(in_back[1], heads, sums, rows, total)
            bad += bool(errs)
            report.append((card, rows, got))
            print(f"[{'통과' if not errs else '확인필요'}] {os.path.basename(out_xls)} — 자료 {len(rows)}줄, 합계 칸 {sum(sums)}개"
                  f"{'  ' + '; '.join(errs) if errs else ''}")
        for o, out_xls, info in made:
            if not info:
                print(f"[요약표] {os.path.basename(out_xls)} — 모양 그대로, 한 장 인쇄 설정")
        sales = {re.sub(r"\s", "", card): (sale_count(got, rows), sale_amount(got)) for card, rows, got in report}
        if summary:
            print("--- 세금계산서 내역 요약표 카드 칸과 대조 (건수·매출금액) ---")
            for key, (cnt, (amt_h, amt)) in sales.items():
                want = summary["cards"].get(key)
                if not want:
                    print(f"  {key}: 요약표에 칸 없음")
                    continue
                same_amt = want[-1] is not None and amt is not None and round(amt) == round(
                    want[-1] if key != "현금영수증" else (want[1] or 0) + (want[2] or 0))
                same_cnt = want[0] is not None and round(cnt) == round(want[0])
                note = "  (참고: 요약표 현금 칸은 사업자/주민자 구분 자료 — 2026-10 은 위하고=파일)" if key == "현금영수증" else ""
                print(f"  {key}: 금액 {'같음' if same_amt else '다름'} · 건수 {'같음' if same_cnt else '다름'}{note}")
        last = []
        wh_out = None
        if a.wehago:
            wh_x, wh_out = wehago_match(a.firm, a.ym, sales, summary, outdir, tmp)
            if os.path.exists(wh_out):
                os.remove(wh_out)
            last.append((wh_x, wh_out, 56))
        # 5) 위하고대조 저장 + 인쇄 (엑셀 한 번)
        if printer:
            outs = sorted(os.path.join(outdir, os.path.splitext(f)[0] + ".xls") for f in files)
            last += [(p, None, printer) for p in outs if os.path.exists(p)]
        excel_batch(last)
        if printer:
            print(f"인쇄: 정리본 {len(last) - bool(wh_out)}개 → {printer}")
        if a.open and wh_out:
            os.startfile(wh_out)
        if bad:
            print(f"★ 재검사 확인필요 {bad}개")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"저장 폴더: {outdir}  (걸린 시간 {time.time() - t0:.0f}초)")


if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        sys.exit(f"멈춤: {e}")
