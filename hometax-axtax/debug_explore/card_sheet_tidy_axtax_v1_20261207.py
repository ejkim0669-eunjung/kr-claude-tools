"""월별 카드사·현금영수증 매출내역 엑셀을 같은 모양으로 정리한다 (타이틀·합계줄·한 장 인쇄, .xls 저장).

python -I card_sheet_tidy_axtax.py "바탕화면\\10월 대광" --firm "(주)대광건화" --ym 2026-10
- 원본은 건드리지 않고 폴더\\정리\\ 에 같은 이름 .xls 로 저장 (있으면 안 덮어씀, --force 로 덮어씀)
- '세금계산서' 가 들어간 파일은 요약표라 모양은 두고 한 장 인쇄만 맞춘다
- 저장 뒤 다시 열어 원본 합계줄·세금계산서 요약표와 대조한다 (금액은 출력하지 않음)
"""
import argparse, os, re, subprocess, sys, tempfile, shutil
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FONT = "맑은 고딕"
SUM_KEYS = ("액", "수수료", "부가", "봉사료", "입금", "건수", "공급가액", "포인트", "제휴", "할인", "무이자", "원천", "결제", "세액")
STOP = ("합계", "합 계", "분기", "이하 여백", "총 ")
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


class Fail(Exception):
    pass


def excel_convert(src, dst, fmt):
    """wehago_card_cash_match_axtax.excel_convert 복사 (fmt 51=.xlsx, 56=.xls)."""
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{src}',0,$true);$w.SaveAs('{dst}',{fmt});$w.Close($false)}}finally{{$x.Quit()}}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=120)
    if not os.path.exists(dst):
        raise Fail(f"엑셀 변환 실패: {os.path.basename(src)} {r.stderr.strip()[:200]}")


def txt(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v not in (None, "") else ""


def to_num(v):
    """'4,309,500원' 같은 글자 숫자를 숫자로. 아니면 그대로."""
    if isinstance(v, str) and re.fullmatch(r"-?[\d,]+(\.\d+)?원?", v.strip()):
        s = v.strip().rstrip("원").replace(",", "")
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
        if hits >= 3 and any(("일" in v or "번호" in v) for v in vals if v) and not any(re.fullmatch(r"[\d,\-./: ]+", v) for v in vals if v):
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


def recheck(out_xls, tmp, heads, sums, rows, total):
    """저장본을 다시 열어 건수·합계를 원본(자료줄 합·원본 합계줄)과 맞춘다. 금액은 돌려주기만 한다."""
    back = os.path.join(tmp, "back.xlsx")
    if os.path.exists(back):
        os.remove(back)
    excel_convert(out_xls, back, 51)
    ws = openpyxl.load_workbook(back, data_only=True).worksheets[0]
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
    return errs, out, (bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage),
            ws.page_setup.fitToWidth in (None, 1), ws.page_setup.fitToHeight in (None, 1))


def tidy_summary(src_xlsx, out_xlsx):
    wb = openpyxl.load_workbook(src_xlsx)
    ws = wb.worksheets[0]
    page_one(ws, landscape=True)
    ws.print_area = ws.dimensions
    wb.save(out_xlsx)


def summary_cards(src_xlsx):
    """세금계산서 내역 요약표 카드 칸: {카드이름: (건수, 금액)} (계산값)."""
    ws = openpyxl.load_workbook(src_xlsx, data_only=True).worksheets[0]
    out = {}
    for r in range(1, ws.max_row + 1):
        name = re.sub(r"\s", "", txt(ws.cell(r, 2).value))
        if name in ("BC", "KB", "삼성", "신한", "롯데", "하나", "현대"):
            out[name] = (ws.cell(r, 3).value, ws.cell(r, 4).value)
        if txt(ws.cell(r, 6).value) == "사업자":
            out["현금영수증"] = (ws.cell(r, 7).value, ws.cell(r, 9).value, ws.cell(r, 10).value)
    return out


def sale_amount(got):
    """합계 칸들 중 '매출금액' 칸 (삼성은 해외 포함 '총 결제금액' 먼저)."""
    for want in (lambda h: "총" in h and "결제" in h,
                 lambda h: ("매출" in h or "결제" in h or "총금액" in h or "매입금액" in h) and "건수" not in h
                 and ("금액" in h or "매출액" in h)):
        h = next((h for h in got if want(h)), None)
        if h:
            return h, got[h]
    return None, None


def sale_count(got, rows):
    h = next((h for h in got if "건수" in h and "해외" not in h and "국내" not in h), None)
    return got[h] if h else len(rows)


def wehago_match(firm, ym, sales, outdir, tmp):
    """위하고 매입매출장 그 달 매출 카드(17·18·19)·현금(22·23·24) 합 ↔ 카드사 파일 합·현금영수증 총금액.
    읽기는 wehago_card_cash_match_axtax.query_wehago 그대로 (상세 합 = 월계 검증 포함). 금액은 파일에만."""
    import time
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
    y = ym[:4]
    if post.get("ym_insa") != y:
        raise Fail(f"SmartA 회계연도({post.get('ym_insa')})가 {y} 이 아님 — 사람이 기수를 바꾼 뒤 다시")
    if wm.month_of(post.get("dm_fndend", "")[:6]) < ym:
        raise Fail(f"위하고 조회기간이 {post.get('dm_fndend')} 까지라 {ym} 이 빠짐")
    try:
        wh = wm.sum_wehago(rows, [ym])
    except wm.Fail as e:
        raise Fail(str(e))
    # 위하고 그 달 유형별 (참고용, 파일에)
    by_type = {}
    for r in rows:
        if r.get("ty_col") is None and wm.month_of(r.get("dm_gubun")) == ym:
            k = ("매출" if r.get("ty_mth") == 1 else "매입", r.get("ty_mth2"))
            c, s = by_type.get(k, (0, 0))
            by_type[k] = (c + 1, s + round(r.get("mn_sum") or 0))
    card_sum = sum(round(v[1][1] or 0) for k, v in sales.items() if k != "현금영수증")
    cash_sum = round(sales["현금영수증"][1][1] or 0) if "현금영수증" in sales else None
    lines = [("카드 매출 (카드사 파일 매출금액 합 ↔ 위하고 17·18·19)", card_sum, wh["card"][ym]),
             ("현금영수증 매출 (총금액 ↔ 위하고 22·23·24)", cash_sum, wh["cash"][ym])]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "위하고대조"
    ws.append([f"{firm} {ym} 카드·현금영수증 매출 ↔ 위하고 매입매출장 대조 ({time.strftime('%Y-%m-%d %H:%M')})"])
    ws["A1"].font = Font(name=FONT, size=14, bold=True)
    ws.append([])
    ws.append(["구분", "자료 합계", "위하고", "차이(자료-위하고)"])
    for label, mine, wehago in lines:
        ws.append([label, mine, wehago, None if mine is None else mine - wehago])
    ws.append([])
    # 위하고 17 줄을 거래처(카드사)로 묶어 카드사 파일과 하나씩 맞춘다
    alias = {"BC": "비씨|BC", "KB": "국민|KB", "하나": "하나|외환"}
    wcard = [r for r in rows if r.get("ty_col") is None and r.get("ty_mth") == 1 and r.get("ty_mth2") in wm.CARD_TYPES
             and wm.month_of(r.get("dm_gubun")) == ym]
    ws.append(["카드사별", "파일 건수", "파일 매출금액", "위하고 줄 수", "위하고 금액", "차이(파일-위하고)", "위하고 날짜(차이 있을 때)"])
    per, used = [], set()
    for k, (cnt, (h, amt)) in sales.items():
        if k == "현금영수증":
            continue
        mine = [r for r in wcard if re.search(alias.get(k, k), r.get("nm_ctrade") or "", re.I)]
        used |= {id(r) for r in mine}
        wsum = sum(round(r.get("mn_sum") or 0) for r in mine)
        d = round(amt or 0) - wsum
        ws.append([k, cnt, amt, len(mine), wsum, d, ", ".join(sorted(str(r.get("da_date")) for r in mine)) if d else ""])
        per.append((k, d))
    left = [r for r in wcard if id(r) not in used]
    if left:
        ws.append(["(카드사 파일 없는 위하고 거래처)", None, None, len(left), sum(round(r.get("mn_sum") or 0) for r in left), None,
                   ", ".join(sorted({r.get("nm_ctrade") or "?" for r in left}))])
    ws.append([])
    ws.append(["위하고 그 달 유형별", "유형번호", "줄 수", "합계"])
    for (t, n), (c, s_) in sorted(by_type.items(), key=lambda kv: (kv[0][0], kv[0][1] or 0)):
        ws.append([t, n, c, s_])
    for row in ws.iter_rows(min_row=3):
        for x in row:
            x.font = Font(name=FONT, size=10)
            if isinstance(x.value, (int, float)) and x.column > 1:
                x.number_format = "#,##0"
    for col_, w in zip("ABCDEFG", (52, 16, 22, 14, 16, 18, 40)):
        ws.column_dimensions[col_].width = w
    page_one(ws, landscape=False)
    o = os.path.join(tmp, "wh.xlsx")
    wb.save(o)
    out = os.path.join(outdir, f"{ym[2:4]}{int(ym[5:])}월 위하고대조.xls")
    if os.path.exists(out):
        os.remove(out)
    excel_convert(o, out, 56)
    print("--- 위하고 매입매출장 대조 ---")
    for label, mine, wehago in lines:
        if mine is None:
            print(f"  {label}: 자료 파일 없음")
        else:
            d = mine - wehago
            print(f"  {label}: {'같음' if d == 0 else f'다름 (차이 {len(str(abs(d)))}자리, 자료가 {"많음" if d > 0 else "적음"})'}"
                  f" · 위하고 {len(str(abs(wehago)))}자리")
    for k, d in per:
        print(f"    {k}: {'같음' if d == 0 else f'다름 (차이 {len(str(abs(d)))}자리, 파일이 {"많음" if d > 0 else "적음"})'}")
    if left:
        print(f"    카드사 파일 없는 위하고 카드 줄 {len(left)}개")
    print(f"  위하고 그 달 유형 {len(by_type)}가지 → {os.path.basename(out)}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("--firm", required=True)
    ap.add_argument("--ym", required=True, help="YYYY-MM")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--wehago", action="store_true", help="위하고 매입매출장(그 달 매출 카드·현금)과 대조 — 9333 크롬 위하고 로그인 필요")
    a = ap.parse_args()
    y, m = a.ym.split("-")
    outdir = os.path.join(a.folder, "정리")
    os.makedirs(outdir, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="cardtidy_")
    files = [f for f in os.listdir(a.folder) if f.lower().endswith((".xls", ".xlsx")) and not f.startswith("~$")
             and re.match(rf"^\d*{int(m)}월", f)]
    report, summary = [], None
    try:
        for f in sorted(files):
            src = os.path.join(a.folder, f)
            base = os.path.splitext(f)[0]
            out_xls = os.path.join(outdir, base + ".xls")
            x = os.path.join(tmp, "src.xlsx")
            if os.path.exists(x):
                os.remove(x)
            excel_convert(src, x, 51)
            card = re.sub(rf"^\d*{int(m)}월\s*", "", base)
            if os.path.exists(out_xls) and not a.force:   # 저장은 건너뛰고 대조용 값만 원본에서 읽는다
                if "세금계산서" in f:
                    summary = summary_cards(x)
                else:
                    heads, rows, _, _ = read_table(openpyxl.load_workbook(x).worksheets[0])
                    got = {h: sum(r[c] for r in rows if isinstance(r[c], (int, float)))
                           for c, h in enumerate(heads) if is_sum_col(h)}
                    report.append((card, rows, heads, got, []))
                print(f"[저장 건너뜀] {base}.xls 이미 있음 (--force 로 덮어씀)")
                continue
            if os.path.exists(out_xls):
                os.remove(out_xls)
            o = os.path.join(tmp, "out.xlsx")
            if "세금계산서" in f:
                summary = summary_cards(x)
                tidy_summary(x, o)
                excel_convert(o, out_xls, 56)
                print(f"[요약표] {base}.xls — 모양 그대로, 한 장 인쇄 설정")
                continue
            name = card if "현금" in card else f"{card}카드"
            heads, sums, rows, total = build(x, o, f"{a.firm} {y}년 {int(m)}월 {name} 매출내역")
            excel_convert(o, out_xls, 56)
            errs, got, fit = recheck(out_xls, tmp, heads, sums, rows, total)
            if fit != (True, True, True):
                errs.append(f"인쇄 맞춤 {fit}")
            report.append((card, rows, heads, got, errs))
            print(f"[{'통과' if not errs else '확인필요'}] {base}.xls — 자료 {len(rows)}줄, 합계 칸 {sum(sums)}개"
                  f" ({', '.join(h for h, s in zip(heads, sums) if s)}){'  ' + '; '.join(errs) if errs else ''}")
        sales = {re.sub(r"\s", "", card): (sale_count(got, rows), sale_amount(got)) for card, rows, heads, got, errs in report}
        if summary:
            print("--- 세금계산서 내역 요약표 카드 칸과 대조 (건수·매출금액) ---")
            for key, (cnt, (amt_h, amt)) in sales.items():
                if key not in summary:
                    print(f"  {key}: 요약표에 칸 없음")
                    continue
                want = summary[key]
                same_amt = want[-1] is not None and amt is not None and round(amt) == round(
                    want[-1] if key != "현금영수증" else (want[1] or 0) + (want[2] or 0))
                same_cnt = want[0] is not None and round(cnt) == round(want[0])
                print(f"  {key}: 금액[{amt_h}] {'같음' if same_amt else '다름'} · 건수 {'같음' if same_cnt else '다름'}")
        if a.wehago:
            wehago_match(a.firm, a.ym, sales, outdir, tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"저장 폴더: {outdir}")


if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        sys.exit(f"멈춤: {e}")
