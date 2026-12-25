# -*- coding: utf-8 -*-
"""도화구조 연구원 급여현황 엑셀 ← 위하고 월별급상여수당지급현황(SWSA0105) '사원별' 1~12월 (위하고 조회만, 화면지도 섹션 39).
  엑셀: 연구원마다 블록(이름 줄 → '수당명' 머리 → 항목 줄, D~I=1~6월, K~P=7~12월). 식 칸은 손대지 않음.
  그 사람 그 달 칸이 전부 비었거나 0 이면 위하고 값으로 채움(노란색), 이미 값이 있으면 대조만(같음/다름 — 다르면 안 고침).
  결과는 원본에 바로 저장(새 파일 안 만듦, 백업은 작업폴더 debug_explore\연구원현황), 저장 뒤 다시 열어 위하고 값과 재검사. 금액은 채팅에 안 냄.
사용(명령 "연구원 급여 명세"): python -I dohwa_research_pay_sheet_axtax.py "연구원 급여현황.xlsx"
  = ① 채우기 → ② --slip 분개 비교 → ③ --ins 4대보험 미리보기 (모두 읽기, 엑셀만 저장). 고치기는 '실제 수정' 뒤
  --slip --month N --apply / --ins N --apply [--only MMDD-번호]. --fill-only, --selftest
"""
import sys, os, re, time, shutil, argparse, datetime, calendar, unicodedata
import openpyxl, openpyxl.utils
from openpyxl.styles import PatternFill
from playwright.sync_api import sync_playwright

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as rs
from wehago_payroll_check_axtax import CDP

FIRM = "도화구조"
MCOL = {m: (3 + m if m <= 6 else 4 + m) for m in range(1, 13)}   # 1~6월 D~I, 7~12월 K~P (J=상반기 계)
OUTDIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "연구원현황")
YELLOW = PatternFill("solid", fgColor="FFFF00")
ACCT_FMT = r'_-* #,##0_-;\-* #,##0_-;_-* "-"_-;_-@_-'   # 회계 서식(사용자 지시 "숫자는 회계로" 2026-12-09)


def set_mcol(ws):
    """첫 '수당명' 머리줄의 '1월'~'12월' 칸으로 MCOL 을 맞춘다 — 도화기술은 D~O 이어짐(상반기 계 없음, 2026-12-09)."""
    r = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "수당명")
    got = {int(m.group(1)): c for c in range(2, ws.max_column + 1) if (m := re.fullmatch(r"(\d{1,2})월", str(ws.cell(r, c).value or "").strip()))}
    if sorted(got) != list(range(1, 13)):
        raise SystemExit(f"머리줄 {r}행에서 1~12월 칸을 못 찾음 — 멈춤")
    MCOL.clear(); MCOL.update(got)


def acct_fmt(ws):
    """B~Q 열 숫자·식 칸 전부 회계 서식 → 바꾼 칸 수."""
    k = 0
    for row in ws.iter_rows(min_col=2, max_col=17):
        for c in row:
            if (isinstance(c.value, (int, float)) or str(c.value or "").startswith("=")) and c.number_format != ACCT_FMT:
                c.number_format = ACCT_FMT; k += 1
    return k


def blocks(ws):
    """{이름: [(행, 항목)]} — '수당명' 머리 바로 위 A칸이 이름, 식 줄(합계)은 뺌."""
    out = {}
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value != "수당명":
            continue
        name = str(ws.cell(r - 1, 1).value or "").strip()
        rows, k = [], r + 1
        while ws.cell(k, 1).value not in (None, "", "수당명") or ws.cell(k, 1).value in (None, "") and str(ws.cell(k, 4).value or "").startswith("="):   # 이름 없는 합계식 줄(도화기술)은 건너 계속
            c3 = str(ws.cell(k, 3).value or "")
            own = re.fullmatch(rf"=SUM\(D{k}:[A-Z]+{k}\)", c3)   # 총계 칸이 제 줄 합계식이면 항목 줄(도화기술 파일이 식으로 바뀜, 2026-12-23)
            if (own or not c3.startswith("=")) and not str(ws.cell(k, 4).value or "").startswith("="):
                rows.append((k, str(ws.cell(k, 1).value).strip()))
            k += 1
        if name:
            out[name] = rows
    return out


def num(v):
    return v if isinstance(v, (int, float)) else 0


def last_month(ws, bl):
    """엑셀 전체에서 값이 있는 마지막 달 — 그 다음 달부터만 새로 채운다(중간에 비운 달은 사람이 일부러 비운 것)."""
    return max([m for rows in bl.values() for m, col in MCOL.items() if any(num(ws.cell(r, col).value) for r, _ in rows)] or [0])


def plan(ws, name, rows, wh, after=0):
    """wh={항목: {월: 금액}} → (채울 [(행,열,값)], 다름 [(항목,월)], 같은 달 수, 위하고에 없는 항목).
    after 달 이하 빈 달과, 블록 안 '해지' 메모가 있는 달부터는 채우지 않음(첫 연구원 26년4월30일 해지 → 5월~ 비움, 2026-12-09)."""
    fill, diff, same, miss = [], [], 0, [lab for _, lab in rows if lab not in wh]
    stop = min([m for m, col in MCOL.items() for r, _ in rows if "해지" in str(ws.cell(r, col).value or "")] or [13])
    for m, col in MCOL.items():
        if all(num(ws.cell(r, col).value) == 0 for r, _ in rows):
            if m <= after or m >= stop:
                continue
            fill +=[(r, col, wh.get(lab, {}).get(m, 0)) for r, lab in rows if wh.get(lab, {}).get(m, 0)]
        else:
            bad = [(lab, m) for r, lab in rows if num(ws.cell(r, col).value) != wh.get(lab, {}).get(m, 0)]
            diff += bad
            same += not bad
    return fill, diff, same, miss


SKIP_EXTRA = {"소득세", "지방소득세", "농특세", "연말정산소득세", "연말정산지방소득세", "연말정산농특세"}
# 급여현황 양식은 세금 줄을 일부러 안 적는다 — 안 빼면 extra_items 가 매번 네 줄을 띄워 보고를 못 읽는다(2026-12-10)


def extra_items(rows, wh):
    """위하고에 값이 있는데 엑셀 블록에 그 줄이 없는 항목 — 채울 자리가 없어 조용히 빠진다
    (아리씨엠 '성과급' 1월이 이렇게 빠졌음, 2026-12-10). plan 의 miss 는 반대 방향(엑셀엔 있고 위하고에 없는 줄)."""
    have = {lab for _, lab in rows} | SKIP_EXTRA
    return [lab for lab, mm in wh.items() if lab not in have and any(mm.values())]

def detail_rows(j):
    """detail 응답 → {항목 이름: {월: 금액}} (같은 이름 항목은 더함 — 근속수당 207·216)."""
    out = {}
    for x in j.get("grp1", []):
        d = out.setdefault(str(x.get("nm_code")).strip(), {})
        for m in range(1, 13):
            d[m] = d.get(m, 0) + int(float(x.get(f"mon_{m}") or 0))
    return out


def read_wehago(names):
    """SWSA0105 사원별 탭, 기간 1~12월 조회 → 왼쪽 사원 그리드를 ↓ 키로 한 줄씩 → 응답의 '이름 [코드]' 확인하며 names 만 모음."""
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        rs.FIRM = FIRM
        sa, new = rs.firm_tab(c, "humanresource")
        try:
            if "/SWSA0105" not in sa.url:
                if not re.search(r"/SW[A-Z]{2}\d{4}\?", sa.url):
                    sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
                    sa.locator("a#SWSA0105").first.click()
                else:
                    sa.evaluate("u => { location.href = u }", re.sub(r"/SW[A-Z]{2}\d{4}\?", "/SWSA0105?", sa.url))
                sa.wait_for_timeout(6000)
            for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
                b.click()
            sa.bring_to_front()
            sa.locator("button.WSC_LUXButton", has_text="사원별").first.click(); sa.wait_for_timeout(2500)
            got = [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()]
            y = datetime.date.today().year
            if got[:2] != [f"{y}.01", f"{y}.12"] or "0. 귀속기준" not in got:
                raise SystemExit(f"조회 조건이 다름 {got[:4]} — 멈춤")
            with sa.expect_response(lambda r: r.url.split("?")[0].endswith("/swsa0105/") and r.request.method == "GET", timeout=20000) as rr:
                sa.get_by_role("button", name="조회", exact=True).click()
            emps = rr.value.json()
            sa.wait_for_timeout(3000)
            want = {rs.norm(n): n for n in names}
            idx = {i: e for i, e in enumerate(emps) if rs.norm(e.get("nm_krname") or "") in want}
            if len(idx) != len(want):
                found = {rs.norm(e["nm_krname"]) for e in idx.values()}
                raise SystemExit(f"위하고 사원 목록에 없는 이름 {[want[k] for k in want if k not in found]} 또는 같은 이름 둘 — 멈춤")
            out = {}
            box = sa.locator("canvas:visible").first.bounding_box(); dpr = sa.evaluate("devicePixelRatio")
            sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * 0.5) / dpr); sa.wait_for_timeout(1500)   # 첫 줄 (응답 없을 수 있음)
            # 첫 줄 사원이 대상이면 ↓ 뒤 ↑ 로 첫 줄 응답을 받는다(피티솔루션 첫 연구원이 0번째, 2026-12-09)
            steps = ([("ArrowDown", 1), ("ArrowUp", 0), ("ArrowDown", 1)] if 0 in idx else [("ArrowDown", 1)]) + [("ArrowDown", i) for i in range(2, max(idx) + 1)]
            for key, i in steps:
                with sa.expect_response(lambda r: "/swsa0105/detail" in r.url, timeout=15000) as dr:
                    sa.keyboard.press(key)
                j = dr.value.json()
                code = str(emps[i]["cd_emp"]).strip()
                tag = str((j.get("grp1") or [{}])[0].get("nm_name") or "")
                if f"[{code}]" not in tag:
                    raise SystemExit(f"{i}번째 줄: 고른 사원 {code} ≠ 응답 {tag[-8:]} — 멈춤")
                if i in idx:
                    out[want[rs.norm(emps[i]["nm_krname"])]] = detail_rows(j)
                sa.wait_for_timeout(200)   # 응답은 expect_response 로 이미 기다림 (700→200, 2026-12-09)
            return out
        finally:
            if new:
                sa.close()


def fix_q(ws):
    """Q열 '=SUM(B95,D95,…,L95)' 꼴(칸 나열) 연간 합계식에 빠진 달(D~I·K~P)을 붙인다 → 고친 행 목록.
    원본 요약표 95~100행이 8월까지만 더했음 — 사용자 승인으로 12월까지(2026-12-09). J(상반기 계) 쓰는 식은 그대로."""
    fixed = []
    for r in range(1, ws.max_row + 1):
        f = ws.cell(r, 17).value
        if re.fullmatch(rf"=SUM\(J{r}:[K-O]{r}\)", str(f or "")):   # 피티솔루션 꼴 '=SUM(J10:M10)' → P 까지(사용자 승인 2026-12-09)
            ws.cell(r, 17).value = f"=SUM(J{r}:P{r})"
            fixed.append(r)
            continue
        m = re.fullmatch(r"=SUM\(((?:[A-P]\d+,)*[A-P]\d+)\)", str(f or ""))
        if not m:
            continue
        cells = m.group(1).split(",")
        if any(not c.endswith(str(r)) for c in cells) or f"J{r}" in cells or f"K{r}" not in cells:
            continue
        miss = [f"{openpyxl.utils.get_column_letter(col)}{r}" for col in MCOL.values() if f"{openpyxl.utils.get_column_letter(col)}{r}" not in cells]
        if miss:
            ws.cell(r, 17).value = f"=SUM({','.join(cells + miss)})"
            fixed.append(r)
    return fixed


def sheet_pay(ws):
    """{이름: {월: 급여 합계}} — 블록에서 '급여 합계' 줄 위 항목 칸을 더함(식 대신 값으로 계산)."""
    out = {}
    for name, rows in blocks(ws).items():
        top = min(r for r, _ in rows)
        end = next((r for r in range(top, ws.max_row + 1) if str(ws.cell(r, 1).value or "").replace(" ", "") == "급여합계"), None)             or next(r for r in range(top, ws.max_row + 1) if str(ws.cell(r, 4).value or "").startswith("="))   # 도화기술: 이름 없는 첫 합계식 줄
        out[name] = {m: sum(num(ws.cell(r, col).value) for r, _ in rows if r < end) for m, col in MCOL.items()}
    return out


def extra_slip(rows, y, m):
    """그 달 추급(특근) 전표 = 2줄, 차변 80200(적요 급여등지급) + 대변 26200 미지급비용. 정확히 하나여야 함 → (일자 MMDD, 전표번호) 또는 이유 글자."""
    keys = sorted({(str(r["da_date"]), str(r["no_acct"])) for r in rows if str(r.get("da_date", "")).startswith(f"{y}{m:02d}")})
    hit = []
    for k in keys:
        ls = [r for r in rows if (str(r["da_date"]), str(r["no_acct"])) == k]
        if len(ls) == 2 and sorted((str(r.get("ty_gubn")), r["cd_acctit"]) for r in ls) == [("3", "80200"), ("4", "26200")] \
                and any(r.get("nm_remark") == rs.REMARK for r in ls if r["cd_acctit"] == "80200"):
            hit.append(k)
    return (hit[0][0][4:], hit[0][1]) if len(hit) == 1 else f"추급 전표(80200/26200 두 줄) {len(hit)}개"


def move_extra(sa, y, m, code, amt, log):
    """추급 전표의 80200 금액에서 amt 를 빼고, 같은 전표에 80400·거래처 code·amt 줄을 넣는다(★쓰기). 재조회로 확인."""
    md = None
    rows = rs.show_period(sa, f"{m:02d}01", f"{m:02d}{calendar.monthrange(y, m)[1]}")
    k = extra_slip(rows, y, m)
    if isinstance(k, str):
        raise SystemExit(f"{m}월 {k} — 안 고치고 멈춤")
    md, no = k
    rows = rs.show_period(sa, md, md)   # 하루치로 다시 띄워 줄 번호 고정
    idx = [i for i, r in enumerate(rows) if str(r["no_acct"]) == no]
    i0 = [i for i in idx if rows[i]["cd_acctit"] == "80200"][0]
    a0 = int(rows[i0]["mn_bungae1"]); cr = sum(int(rows[i].get("mn_bungae2") or 0) for i in idx)
    if a0 <= amt:
        raise SystemExit(f"{m}월 추급 전표 80200 금액이 옮길 금액보다 작음 — 멈춤")
    rs.edit(sa, i0, "mn_bungae1", a0, a0 - amt)
    log(f"  {m}월 전표 {md}-{no}: 80200 {len(str(a0))}자리 → {len(str(a0 - amt))}자리", f"({a0} → {a0 - amt})")
    rows = rs.show_period(sa, md, md)
    idx = [i for i, r in enumerate(rows) if str(r["no_acct"]) == no]
    rs.insert_line(sa, rows, [i for i in idx if str(rows[i].get("ty_gubn")) == "3"], code, amt)
    rows = rs.show_period(sa, md, md)
    ls = [r for r in rows if str(r["no_acct"]) == no]
    dr = sum(int(r.get("mn_bungae1") or 0) for r in ls); crr = sum(int(r.get("mn_bungae2") or 0) for r in ls)
    ok = any(r["cd_acctit"] == rs.FIRMS[FIRM][0] and r.get("cd_trade") == code and int(r.get("mn_bungae1") or 0) == amt for r in ls)
    log(f"  재조회: 80400 줄 {'있음' if ok else '없음'}, 차변합=대변합 {dr == crr == cr}")
    if not ok or not dr == crr == cr:
        raise SystemExit("재조회가 기대와 다름 — 사람 확인")


def slip_compare(xlsx, only=None, apply=False):
    """--slip: 엑셀 연구원별 월 급여 합계 ↔ 위하고 일반전표 80400 차변 줄(거래처=연구원) 월 합. 읽기만, 엑셀 저장 안 함.
    --apply(★쓰기, 사람이 '실제 수정' 한 뒤): 분개가 적은 칸을 그달 추급 전표 80200 → 80400 연구원 줄로 옮김(move_extra) 뒤 다시 비교.
    결과 debug_explore\\연구원현황\\분개대조_YYYYMMDD_HHMM.txt (금액은 파일에만)."""
    t0 = time.time()
    ws = openpyxl.load_workbook(xlsx, data_only=False).active
    set_mcol(ws)
    sp = sheet_pay(ws)
    months = only or list(range(1, last_month(ws, blocks(ws)) + 1))
    acct, _, codes = rs.FIRMS[FIRM]
    miss = [n for n in sp if n not in codes]
    if miss:
        raise SystemExit(f"엑셀 이름 {len(miss)}명이 연구원 분개 거래처 코드(FIRMS)에 없음 — 멈춤")
    name_of = {v: k for k, v in codes.items()}
    slip = {n: {} for n in sp}; other = {}
    os.makedirs(OUTDIR, exist_ok=True)
    path = os.path.join(OUTDIR, f"분개대조_{datetime.datetime.now():%Y%m%d_%H%M}.txt")
    f = open(path, "w", encoding="utf-8")
    log = lambda s, secret="": (print(s), f.write(s + (" " + secret if secret else "") + "\n"))
    y = datetime.date.today().year

    def read_month(sa, m, rows=None):
        """rows 를 주면 그걸로(1~N월 한 번 조회한 것), 없으면 그 달만 조회(고친 뒤 다시 볼 때)."""
        if rows is None:
            rows = rs.show_period(sa, f"{m:02d}01", f"{m:02d}{calendar.monthrange(y, m)[1]}")
        rows = [r for r in rows if str(r.get("da_date", "")).startswith(f"{y}{m:02d}")]
        if not rows:
            raise SystemExit(f"{m}월 일반전표가 0줄 — 읽기 확인 필요, 멈춤")
        for n in slip:
            slip[n].pop(m, None)
        other.pop(m, None)
        for r in rows:
            if r.get("cd_acctit") == acct and str(r.get("ty_gubn")) == "3":
                n = name_of.get(r.get("cd_trade"))
                if n:
                    slip[n][m] = slip[n].get(m, 0) + int(r.get("mn_bungae1") or 0)
                else:
                    other[m] = other.get(m, 0) + int(r.get("mn_bungae1") or 0)

    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        rs.FIRM = FIRM
        rs.ACCT, rs.ACCT_IN, rs.RESEARCHERS = rs.FIRMS[FIRM]   # insert_line 이 쓰는 값
        sa = rs.open_slip(c)
        sa.bring_to_front()
        allrows = rs.show_period(sa, f"{months[0]:02d}01", f"{months[-1]:02d}{calendar.monthrange(y, months[-1])[1]}")   # 한 번에(달마다 조회 110초 → 2026-12-09 단축)
        for m in months:
            read_month(sa, m, allrows)
            short = [(n, sp[n][m] - slip[n].get(m, 0)) for n in sp if slip[n].get(m, 0) < sp[n][m]]
            if apply and short:
                for n, amt in short:
                    log(f"{m}월 {n[0]}OO 분개가 적음 → 추급 전표에서 80400 으로 옮김")
                    move_extra(sa, y, m, codes[n], amt, log)
                read_month(sa, m)
                time.sleep(2)
    same, lines = 0, []
    f.write("이름\t월\t엑셀 급여합계\t분개 80400\t차이\n")
    for n in sp:
        for m in months:
            a, b = sp[n][m], slip[n].get(m, 0)
            f.write(f"{n}\t{m}\t{a}\t{b}\t{b - a}\n")
            if a == b:
                same += 1
            else:
                lines.append(f"{n[0]}OO {m}월: 차이 {len(str(abs(b - a)))}자리 ({'분개가 많음' if b > a else '분개가 적음'})")
    for m, v in other.items():
        f.write(f"연구원 아닌 거래처\t{m}\t\t{v}\n")
    f.close()
    print(f"엑셀 ↔ 위하고 {acct} 분개: 같음 {same}칸, 다름 {len(lines)}칸 ({len(sp)}명 × {len(months)}달)")
    for l in lines:
        print("  " + l)
    if other:
        print(f"  연구원 아닌 거래처의 {acct} 차변 줄 있는 달: {sorted(other)}")
    print(f"결과 파일 {path}")
    print(f"[시간] 전체 {time.time() - t0:.0f}초")


# ---------- 연구원 4대보험 회사부담분 → 82300 경상연구개발비 (화면지도 39-2) ----------
INS = {"국민연금": (("국민연금",), ("국민연금예수",), "81700"),
       "국민건강": (("건강보험", "장기요양보험료"), ("건강보험등예수", "장기요양보험예수"), "82100"),
       "고용보험": (("고용보험",), ("고용보험예수",), "82100")}
ACC_IN = {"82300": "823", "81700": "817", "82100": "821", "25400": "254"}   # 계정 칸에 치는 값(80400→804 와 같은 꼴)


def amt_of(r):
    return int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)


def ins_plan(ws, rows, y, pay_m):
    """납부월 pay_m 의 연금·건강·고용 납부 전표마다 할 일. 연구원 몫 R = 보험료월(pay_m-1) 엑셀 연구원 공제액.
    회사부담 줄이 있으면 그 줄 − R, 82300 R 추가. 없으면(회사부담이 예수금에 다 있음) 예수금 → 전달 급여 예수, 회사부담 줄(나머지 − R)·82300 R 추가.
    → [(일자 MMDD, 전표번호, 종류, 납부액, [(할일, 계정, 지금, 새 값)])]"""
    bl = blocks(ws); prem = pay_m - 1
    ded = lambda labs: sum(num(ws.cell(r, MCOL[prem]).value) for rr in bl.values() for r, lab in rr if lab in labs)
    out = []
    for k, (labs, wk, comp) in INS.items():
        if k == "국민건강" and FIRM == "도화기술":   # 도화기술 장부는 건강 82300 에 건강보험정산도 넣음(2~9월 납부 전표와 대조, 2026-12-09)
            labs, wk = labs + ("건강보험정산",), wk + ("기타예수금",)   # 정산분은 급여 때 '기타예수금'으로 뗌(2~9월 예수 대조 8/8)
        keys = {(str(r["da_date"]), str(r["no_acct"])) for r in rows if str(r["da_date"])[:6] == f"{y}{pay_m:02d}" and k in str(r.get("nm_remark")) and r["cd_acctit"] == "10300"}
        if len(keys) != 1:
            raise SystemExit(f"{pay_m}월 {k} 납부 전표 {len(keys)}개 — 멈춤")
        key = keys.pop(); ls = [r for r in rows if (str(r["da_date"]), str(r["no_acct"])) == key]
        if any(r["cd_acctit"] == "82300" for r in ls):
            out.append((key[0][4:], key[1], k, 0, [])); continue   # 이미 됨
        R = ded(labs)
        tot = sum(amt_of(r) for r in ls if r["cd_acctit"] == "10300")
        ye = sum(amt_of(r) for r in ls if r["cd_acctit"] == "25400")
        co = sum(amt_of(r) for r in ls if r["cd_acctit"] == comp)
        wh = sum(amt_of(r) for r in rows if str(r["da_date"])[:6] == f"{y}{prem:02d}" and r["cd_acctit"] == "25400" and str(r.get("ty_gubn")) in ("2", "4") and any(w in str(r.get("nm_remark")) for w in wk))
        todo = [("고침", comp, co, co - R), ("추가", "82300", 0, R)] if co else \
               [("고침", "25400", ye, wh), ("추가", comp, 0, ye - wh - R), ("추가", "82300", 0, R)]
        if R <= 0 or any(n <= 0 for *_, n in todo) or len(ls) != (2 + (1 if co else 0)):
            raise SystemExit(f"{pay_m}월 {k} 전표 모양·금액이 예상과 다름 — 멈춤")
        out.append((key[0][4:], key[1], k, tot, todo))
    return out


def ins_plan_pt(ws, rows, y, pay_m):
    """피티솔루션: 납부월 pay_m 의 'YYMM사회보험' 전표 하나(연금·건강 한 전표, 2026-12-09 확인).
    82300 두 줄 = 보험료월(적요 YYMM) 연구원 국민연금 / 건강+장기요양+건강보험정산 (1~9월 장부와 맞음), 거래처는 81700·82100 줄 것.
    81700·82100 에서 그만큼 빼고 82300 추가 → 전표 합 그대로. 반환 꼴은 ins_plan 과 같고 todo 에 거래처가 붙음."""
    bl = blocks(ws)
    ded = lambda mo, labs: sum(num(ws.cell(r, MCOL[mo]).value) for rr in bl.values() for r, lab in rr if lab in labs)
    keys = {(str(r["da_date"]), str(r["no_acct"])) for r in rows if str(r["da_date"])[:6] == f"{y}{pay_m:02d}" and r["cd_acctit"] == "10300"
            and re.fullmatch(r"\d{4}사회보험", unicodedata.normalize("NFKC", str(r.get("nm_remark") or "")).strip())}
    if len(keys) != 1:
        raise SystemExit(f"{pay_m}월 사회보험 납부 전표 {len(keys)}개 — 멈춤")
    key = keys.pop(); ls = [r for r in rows if (str(r["da_date"]), str(r["no_acct"])) == key]
    if any(r["cd_acctit"] == "82300" for r in ls):
        return [(key[0][4:], key[1], "사회보험", 0, [])]
    rem = unicodedata.normalize("NFKC", str(ls[0]["nm_remark"])).strip()
    prem = int(rem[2:4])
    if int(rem[:2]) != y % 100 or not 1 <= prem <= 12:
        raise SystemExit(f"{pay_m}월 사회보험 전표 보험료월이 올해가 아님 — 멈춤")
    todo = []
    for comp, labs in (("81700", ("국민연금",)), ("82100", ("건강보험", "장기요양보험료", "건강보험정산"))):
        c = [r for r in ls if r["cd_acctit"] == comp and str(r.get("ty_gubn")) == "3"]
        R = ded(prem, labs)
        if len(c) != 1 or R <= 0 or amt_of(c[0]) <= R:
            raise SystemExit(f"{pay_m}월 사회보험 전표 {comp} 줄·금액이 예상과 다름 — 멈춤")
        todo += [("고침", comp, amt_of(c[0]), amt_of(c[0]) - R), ("추가", "82300", 0, R, c[0].get("cd_trade"))]
    return [(key[0][4:], key[1], "사회보험", sum(amt_of(r) for r in ls if r["cd_acctit"] == "10300"), todo)]


def ins_plan_ar(ws, rows, y, pay_m):
    """아리씨엠: 납부월 pay_m 의 '(N월)사회보험합산료' 전표 하나(10300 + 25400 셋 + 81700 연금 + 82100 건강·고용·산재, 2026-12-10).
    회사부담 줄(거래처 국민연금 81700 / 건강보험 82100 / 고용보험 82100)에서 보험료월(pay_m-1) 연구원 공제액을 빼고 82300 같은 거래처로 추가.
    산재는 연구원 공제액이 없어 안 건드림. 회사부담 줄이 없는 전표(25400 하나로 몰아 넣은 10·11월 납부)는 멈춤 — 회사부담을 보험별로 나눌 근거가 없음."""
    if pay_m == 1 and PREV_WS is None:
        raise SystemExit("1월 납부는 전년 12월분 — --prev 전년 급여현황 엑셀이 있어야 함, 멈춤")
    src = PREV_WS if pay_m == 1 else ws   # 1월 납부 = 전년 12월 보험료(2026-12-10 사람 지시로 2026-01 납부분도 넣음)
    bl = blocks(src); prem = 12 if pay_m == 1 else pay_m - 1
    col = (PREV_MCOL or MCOL)[12] if pay_m == 1 else MCOL[prem]   # 전년 시트 월 칸은 그 시트 머리줄로(ins_run 이 MCOL 을 올해 시트로 다시 잡음)
    ded = lambda labs: sum(num(src.cell(r, col).value) for rr in bl.values() for r, lab in rr if lab in labs)
    keys = {(str(r["da_date"]), str(r["no_acct"])) for r in rows if str(r["da_date"])[:6] == f"{y}{pay_m:02d}" and r["cd_acctit"] == "10300"
            and "사회보험합산" in unicodedata.normalize("NFKC", str(r.get("nm_remark") or ""))}
    if len(keys) != 1:
        raise SystemExit(f"{pay_m}월 사회보험합산료 납부 전표 {len(keys)}개 — 멈춤")
    key = keys.pop(); ls = [r for r in rows if (str(r["da_date"]), str(r["no_acct"])) == key]
    if any(r["cd_acctit"] == "82300" for r in ls):
        return [(key[0][4:], key[1], "사회보험", 0, [])]
    mm = re.match(r"(\d{1,2})월", unicodedata.normalize("NFKC", str(ls[0].get("nm_remark") or "")).strip())
    if mm and int(mm.group(1)) != prem:
        raise SystemExit(f"{pay_m}월 납부 전표 적요의 보험료월이 {mm.group(1)}월 — {prem}월 아님, 멈춤")
    todo = []
    for comp, who, labs in (("81700", "국민연금", ("국민연금",)), ("82100", "건강보험", ("건강보험", "장기요양보험료")), ("82100", "고용보험", ("고용보험",))):
        c = [r for r in ls if r["cd_acctit"] == comp and str(r.get("ty_gubn")) == "3" and str(r.get("nm_trade") or "").strip() == who]
        R = ded(labs)
        if len(c) != 1:
            raise SystemExit(f"{pay_m}월 납부 전표에 회사부담 {comp} {who} 줄 {len(c)}개 — 확인필요(25400 하나로 몰아 넣은 전표면 보험별 회사부담을 나눌 근거 없음), 멈춤")
        if R <= 0 or amt_of(c[0]) <= R:
            raise SystemExit(f"{pay_m}월 {who} 회사부담 줄 금액이 연구원 몫보다 작거나 연구원 몫 0 — 멈춤")
        tr = c[0].get("cd_trade")
        todo += [("고침", comp, amt_of(c[0]), amt_of(c[0]) - R, tr), ("추가", "82300", 0, R, tr)]
    return [(key[0][4:], key[1], "사회보험", sum(amt_of(r) for r in ls if r["cd_acctit"] == "10300"), todo)]


def fill_new_line(sa, at, acct, trade, amt, remark):
    """Insert 로 만든 새 줄(at) 칸 채우기. 위하고가 거래처를 앞 줄에서 복사하고 금액을 차액으로 미리 채움(2026-12-09) →
    칸마다 지금 값을 읽어 넣을 값과 같으면 건너뜀(금액은 같아도 Enter 로 확정해야 줄이 저장됨)."""
    for col, val in (("ty_gubn", "3"), ("cd_acctit", ACC_IN[acct]), ("cd_trade", trade), ("mn_bungae1", amt), ("nm_remark", remark)):
        if not val:
            continue
        cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({at})").get(col) or "").replace(",", "")
        if col == "cd_acctit" and cur == acct or col != "mn_bungae1" and cur == str(val):
            continue
        rs.edit(sa, at, col, "" if cur in ("", "0") else cur, val)


def ins_apply(sa, y, md, no, todo, log):
    """한 전표: 고침 → 추가(마지막 차변 줄 자리에 Insert, 구분3·계정·거래처·금액·적요) → 재조회 대조(★쓰기)."""
    def slip():
        rows = rs.show_period(sa, md, md)
        return rows, [i for i, r in enumerate(rows) if str(r["no_acct"]) == no]
    rows, idx = slip()
    want = sorted((rows[i]["cd_acctit"], amt_of(rows[i])) for i in idx if str(rows[i].get("ty_gubn")) == "3")
    for t, acct, old, new, *_ in todo:
        want.remove((acct, old)) if t == "고침" else None
        want.append((acct, new))
    want.sort()
    added = []   # (계정, 금액, 넣은 거래처) — 재조회 때 거래처까지 확인
    for t, acct, old, new, *tr in todo:
        if t == "고침":
            i = [i for i in idx if rows[i]["cd_acctit"] == acct and str(rows[i].get("ty_gubn")) == "3" and (not tr or rows[i].get("cd_trade") == tr[0])]
            if len(i) != 1 or amt_of(rows[i[0]]) != old:
                raise SystemExit(f"전표 {md}-{no} {acct} 줄이 계획 때와 다름 — 멈춤")
            rs.edit(sa, i[0], "mn_bungae1", old, new)
            log(f"  고침 {acct} {len(str(old))}자리 → {len(str(new))}자리", f"({old} → {new})")
    for t, acct, old, new, *tr in todo:
        if t != "추가":
            continue
        rows, idx = slip()
        ref = [i for i in idx if rows[i]["cd_acctit"] == "25400"] or [i for i in idx if str(rows[i].get("ty_gubn")) == "3"]
        trade, remark = (tr[0] if tr else rows[ref[0]].get("cd_trade") or ""), rows[ref[0]].get("nm_remark") or ""
        at = max(i for i in idx if str(rows[i].get("ty_gubn")) == "3")
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
        sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
        g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
        if [i for i, r in enumerate(g) if r.get("lineInsert") == "1"] != [at] or str(g[at].get("no_acct")) != no:
            raise SystemExit(f"새 줄 위치가 {at} 아님 — 멈춤")
        fill_new_line(sa, at, acct, trade, new, remark)
        added.append((acct, new, trade))
        log(f"  추가 {acct} {len(str(new))}자리", f"({new})")
    rows, idx = slip()
    got = sorted((rows[i]["cd_acctit"], amt_of(rows[i])) for i in idx if str(rows[i].get("ty_gubn")) == "3")
    ok = got == want   # 고친 뒤 차변 줄 전체가 계획과 같아야 함
    # 거래처를 정한 추가 줄은 거래처까지 확인(2026-12-09 피티 10월 전표에서 둘째 82300 줄 거래처가 앞 줄 것으로 남은 일 있음)
    ok = ok and all(any(rows[i]["cd_acctit"] == a and amt_of(rows[i]) == n and str(rows[i].get("cd_trade") or "").strip() == str(tr).strip() for i in idx)
                    for a, n, tr in added)   # 도화기술 11월 국민건강 82300 거래처가 빈 채 저장된 일 있음(2026-12-09)
    dr = sum(int(rows[i].get("mn_bungae1") or 0) for i in idx); cr = sum(int(rows[i].get("mn_bungae2") or 0) for i in idx)
    log(f"  재조회: 계획대로 {ok}, 차변합=대변합 {dr == cr}")
    if not ok or dr != cr:
        raise SystemExit("재조회가 계획과 다름 — 사람 확인")


PREV_MCOL = None
PREV_WS = None   # --prev: 전년 급여현황 시트(1월 납부 = 전년 12월분, 아리씨엠 ins_plan_ar 만 씀)


def ins_run(xlsx, months, apply, only_no=None):
    """--ins: 미리보기(읽기) / --apply 실제 수정. only_no='MMDD-번호' 면 그 전표 하나만(처음 시험용)."""
    t0 = time.time()
    ws = openpyxl.load_workbook(xlsx).active
    set_mcol(ws)
    os.makedirs(OUTDIR, exist_ok=True)
    f = open(os.path.join(OUTDIR, f"4대보험분개_{datetime.datetime.now():%Y%m%d_%H%M}.txt"), "w", encoding="utf-8")
    log = lambda s_, secret="": (print(s_), f.write(s_ + (" " + secret if secret else "") + "\n"), f.flush())
    y = datetime.date.today().year
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        rs.FIRM = FIRM
        sa = rs.open_slip(c); sa.bring_to_front()
        allrows = rs.show_period(sa, f"{max(min(months) - 1, 1):02d}01", f"{max(months):02d}{calendar.monthrange(y, max(months))[1]}")   # 전달 급여 예수 + 납부월들 한 번에
        done = 0
        for pm in months:
            try:
                plans = {"피티솔루션": ins_plan_pt, "아리씨엠": ins_plan_ar}.get(FIRM, ins_plan)(ws, allrows, y, pm)
            except SystemExit as e:
                log(f"{pm}월 납부: " + ("납부 전표 못 찾음(적요·10300 기준 0개 — 전표가 없는지 적요가 다른 모양인지 확인)" if "전표 0개" in str(e) else str(e))); continue   # '줄 0개' 는 그대로 보여야 함(아리씨엠 10월, 2026-12-10)
            for md, no, k, tot, todo in plans:
                if only_no and f"{md}-{no}" != only_no:
                    continue
                if not todo:
                    done += 1; continue
                log(f"{md} 전표{no} {k}: " + (" / ".join(f"{t} {a} {len(str(n))}자리" for t, a, o, n, *_ in todo) or "이미 82300 있음"),
                    " ".join(f"[{t} {a} {o}→{n}]" for t, a, o, n, *_ in todo))
                if apply and todo:
                    ins_apply(sa, y, md, no, todo, log)
                    time.sleep(2)
    log(f"82300 이미 있는 납부 전표 {done}개 (건너뜀)")
    log(f"[시간] 전체 {time.time() - t0:.0f}초")
    f.close()


def selftest():
    wb = openpyxl.Workbook(); ws = wb.active
    ws["A1"] = "홍길동"; ws["A2"] = "수당명"
    for r, lab in ((3, "기본급"), (4, "상여"), (5, "근속수당")):
        ws.cell(r, 1, lab)
    ws["A6"] = "급여 합계"; ws["D6"] = "=SUM(D3:D5)"
    ws["D3"] = 100; ws["E3"] = 100; ws["E5"] = 1       # 1월 같음, 2월 다름(근속수당), 3~12월 빈칸
    b = blocks(ws)
    assert b == {"홍길동": [(3, "기본급"), (4, "상여"), (5, "근속수당")]}, b
    wh = {"기본급": {m: 100 for m in range(1, 13)}, "근속수당": {m: 0 for m in range(1, 13)}}
    fill, diff, same, miss = plan(ws, "홍길동", b["홍길동"], wh)
    assert same == 1 and diff == [("근속수당", 2)] and miss == ["상여"], (same, diff, miss)
    assert len(fill) == 10 and fill[0] == (3, 6, 100) and (3, MCOL[7], 100) in fill, fill
    # extra_items: 위하고에 값이 있는데 엑셀에 줄이 없는 항목만 (값 0 인 항목·엑셀에 있는 항목은 안 잡음, 2026-12-10)
    assert extra_items(b["홍길동"], wh) == [], extra_items(b["홍길동"], wh)
    wh2 = dict(wh, 성과급={1: 500, **{m: 0 for m in range(2, 13)}}, 식대={m: 0 for m in range(1, 13)})
    assert extra_items(b["홍길동"], wh2) == ["성과급"], extra_items(b["홍길동"], wh2)
    assert extra_items(b["홍길동"], dict(wh2, 소득세={1: 9})) == ["성과급"], "세금 줄은 SKIP_EXTRA 로 빼야 함"
    assert plan(ws, "홍길동", b["홍길동"], wh, after=6)[0] == [(3, MCOL[m], 100) for m in range(7, 13)]
    ws["H4"] = "26년4월30일 해지"   # 5월 칸 메모 → 5월부터 안 채움
    assert [m for _, c, _ in plan(ws, "홍길동", b["홍길동"], wh)[0] for m, cc in MCOL.items() if cc == c] == [3, 4]
    assert last_month(ws, b) == 2
    ws["Q20"] = "=SUM(B20,D20,E20,F20,G20,H20,I20,K20,L20)"; ws["Q21"] = "=SUM(J21:P21)"
    assert acct_fmt(ws) > 0 and ws["D3"].number_format == ACCT_FMT and acct_fmt(ws) == 0
    assert fix_q(ws) == [20] and ws["Q20"].value.endswith(",L20,M20,N20,O20,P20)") and fix_q(ws) == []
    ws["Q22"] = "=SUM(J22:M22)"; ws["Q23"] = "=SUM(Q6:Q22)"
    assert fix_q(ws) == [22] and ws["Q22"].value == "=SUM(J22:P22)" and ws["Q23"].value == "=SUM(Q6:Q22)"
    R = lambda no, g, ac, rem="": {"da_date": "20261125", "no_acct": no, "ty_gubn": g, "cd_acctit": ac, "nm_remark": rem}
    assert extra_slip([R(20, "3", "80200", "급여등지급"), R(20, "3", "80400"), R(20, "4", "10300"), R(21, "3", "80200", "급여등지급"), R(21, "4", "26200")], 2026, 11) == ("1125", "21")
    assert isinstance(extra_slip([R(21, "3", "80200", "급여등지급"), R(21, "4", "26200"), R(22, "3", "80200", "급여등지급"), R(22, "4", "26200")], 2026, 11), str)
    assert sheet_pay(ws)["홍길동"][1] == 100 and sheet_pay(ws)["홍길동"][2] == 101
    j = {"grp1": [{"nm_code": "근속수당", "mon_1": "10"}, {"nm_code": "근속수당 ", "mon_1": 5}]}
    assert detail_rows(j)["근속수당"][1] == 15
    w2 = openpyxl.Workbook().active
    for r, v in ((1, "가"), (2, "수당명"), (3, "기본급"), (4, "급여 합계"), (5, "국민연금"), (6, "건강보험"), (7, "장기요양보험료"), (8, "건강보험정산")):
        w2.cell(r, 1, v)
    w2.cell(5, MCOL[9], 10); w2.cell(6, MCOL[9], 7); w2.cell(7, MCOL[9], 1)
    L = lambda ac, g, a, tr="": {"da_date": "20261012", "no_acct": "5", "ty_gubn": g, "cd_acctit": ac, "mn_bungae1": a if g == "3" else 0,
                                 "mn_bungae2": a if g == "4" else 0, "cd_trade": tr, "nm_remark": "２６０９사회보험"}
    pl = ins_plan_pt(w2, [L("10300", "4", 200), L("25400", "3", 50), L("81700", "3", 60, "N"), L("82100", "3", 90, "H")], 2026, 10)
    assert pl == [("1012", "5", "사회보험", 200, [("고침", "81700", 60, 50), ("추가", "82300", 0, 10, "N"), ("고침", "82100", 90, 82), ("추가", "82300", 0, 8, "H")])], pl
    # ins_plan_ar: 회사부담 줄 셋을 거래처로 가려 빼고 82300 같은 거래처로, 산재 82100 은 안 건드림(2026-12-10)
    w2.cell(9, 1, "고용보험"); w2.cell(9, MCOL[9], 3)
    A = lambda ac, g, a, nm, rem="9월사회보험합산료": dict(L(ac, g, a, nm), nm_trade=nm, nm_remark=rem)
    sl = [A("10300", "4", 300, "은행"), A("25400", "3", 20, "국민연금"), A("81700", "3", 60, "국민연금"), A("82100", "3", 5, "산재보험"),
          A("82100", "3", 90, "건강보험"), A("82100", "3", 40, "고용보험")]
    pa = ins_plan_ar(w2, sl, 2026, 10)
    assert pa[0][4] == [("고침", "81700", 60, 50, "국민연금"), ("추가", "82300", 0, 10, "국민연금"), ("고침", "82100", 90, 82, "건강보험"),
                        ("추가", "82300", 0, 8, "건강보험"), ("고침", "82100", 40, 37, "고용보험"), ("추가", "82300", 0, 3, "고용보험")], pa
    for bad in ([A("10300", "4", 300, "은행"), A("25400", "3", 300, "국민연금")], [dict(x, nm_remark="8월사회보험합산료") for x in sl]):
        try:
            ins_plan_ar(w2, bad, 2026, 10); raise AssertionError("멈춰야 함")
        except SystemExit:
            pass
    assert ins_plan_ar(w2, sl + [A("82300", "3", 1, "국민연금")], 2026, 10)[0][4] == []
    global PREV_WS
    try:
        ins_plan_ar(w2, [dict(x, da_date="20260102") for x in sl], 2026, 1); raise AssertionError("--prev 없으면 멈춰야 함")
    except SystemExit:
        pass
    pw = openpyxl.Workbook().active
    for r, v in ((1, "가"), (2, "수당명"), (3, "국민연금"), (4, "건강보험"), (5, "고용보험")):
        pw.cell(r, 1, v)
    pw.cell(3, MCOL[12], 7); pw.cell(4, MCOL[12], 6); pw.cell(5, MCOL[12], 2)
    PREV_WS = pw
    try:
        j1 = ins_plan_ar(w2, [dict(x, da_date="20260102", nm_remark="사회보험합산") for x in sl], 2026, 1)[0][4]
    finally:
        PREV_WS = None
    assert [t[3] for t in j1 if t[0] == "추가"] == [7, 6, 2], j1
    w3 = openpyxl.Workbook().active   # 도화기술 꼴: 1~12월 D~O 이어짐, 이름 없는 합계식 줄 뒤 보험 줄
    w3["A1"] = "을"; w3["A2"] = "수당명"
    for k in range(12):
        w3.cell(2, 4 + k, f"{k + 1}월")
    w3["A3"] = "기본급"; w3["D3"] = 5; w3["F3"] = 4; w3["D4"] = "=SUM(D3)"; w3["A5"] = "국민연금"; w3["F5"] = 2; w3["B7"] = "1월"; w3["A8"] = "국민연금"
    keep = dict(MCOL); set_mcol(w3)
    try:
        assert MCOL[1] == 4 and MCOL[12] == 15, MCOL
        assert blocks(w3) == {"을": [(3, "기본급"), (5, "국민연금")]}, blocks(w3)
        assert sheet_pay(w3)["을"][1] == 5 and sheet_pay(w3)["을"][3] == 4
    finally:
        MCOL.clear(); MCOL.update(keep)
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--firm", default="도화구조", help="위하고 회사 이름 (피티솔루션 등, 2026-12-09)")
    ap.add_argument("--slip", action="store_true", help="엑셀 ↔ 위하고 연구원 급여 분개(일반전표 80400) 비교만, 읽기")
    ap.add_argument("--month", type=int, help="--slip 때 그 달만 (예: 11)")
    ap.add_argument("--ins", help="연구원 4대보험 회사부담분 → 82300: 납부월 '10,11' (미리보기, --apply 면 실제)")
    ap.add_argument("--fill-only", action="store_true", help="1단계(엑셀 채우기)만")
    ap.add_argument("--prev", help="--ins 1 때 전년 급여현황 엑셀(1월 납부 = 전년 12월 보험료, 아리씨엠)")
    ap.add_argument("--only", help="--ins --apply 때 전표 하나만 'MMDD-번호' (처음 시험)")
    ap.add_argument("--apply", action="store_true", help="--slip 과 함께: 분개 적은 칸을 추급 전표에서 80400 으로 옮김(★쓰기, '실제 수정' 뒤에만)")
    a = ap.parse_args()
    global FIRM
    FIRM = a.firm
    if a.selftest or not a.xlsx:
        return selftest()
    if a.prev:
        global PREV_WS
        global PREV_MCOL
        PREV_WS = openpyxl.load_workbook(a.prev).active
        set_mcol(PREV_WS); PREV_MCOL = dict(MCOL)
    if a.ins:
        return ins_run(a.xlsx, [int(x) for x in a.ins.split(",")], a.apply, a.only)
    if a.slip:
        return slip_compare(a.xlsx, [a.month] if a.month else None, a.apply)
    t0 = time.time()
    wb = openpyxl.load_workbook(a.xlsx)
    ws = wb.active
    set_mcol(ws)
    bl = blocks(ws)
    print(f"엑셀 연구원 블록 {len(bl)}개")
    after = last_month(ws, bl)
    print(f"엑셀에 값이 있는 마지막 달 {after}월 → 그 다음 달부터 채움")
    t1 = time.time(); wh = read_wehago(list(bl)); t_wh = time.time() - t1
    total_fill, report = 0, []
    for name, rows in bl.items():
        fill, diff, same, miss = plan(ws, name, rows, wh[name], after)
        for r, col, v in fill:
            ws.cell(r, col).value = v
            ws.cell(r, col).fill = YELLOW
        total_fill += len(fill)
        filled_m = sorted({m for _, col, _ in fill for m, cc in MCOL.items() if cc == col})
        ex = extra_items(rows, wh[name])
        report.append(f"{name[0]}OO: 대조 같음 {same}달, 다름 {len(diff)}칸 {sorted({m for _, m in diff})}월, 채움 {len(fill)}칸 {filled_m}월"
                      + (f", 엑셀엔 있고 위하고에 없는 항목 {miss}" if miss else "")
                      + (f", ★엑셀에 줄이 없어 못 채운 위하고 항목 {ex} — 줄을 넣을지 사람이 정할 것" if ex else ""))
        if diff:
            report.append("   다른 항목: " + ", ".join(f"{lab} {m}월" for lab, m in diff))
    dst = a.xlsx   # 새 파일 만들지 않고 원본에 저장(사용자 지시 2026-12-09). 원본 백업은 작업폴더에만
    bk = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "연구원현황",
                      f"백업_{os.path.splitext(os.path.basename(a.xlsx))[0]}_{datetime.datetime.now():%m%d_%H%M}.xlsx")
    os.makedirs(os.path.dirname(bk), exist_ok=True)
    shutil.copyfile(a.xlsx, bk)
    qfix = fix_q(ws)
    nfmt = acct_fmt(ws)
    wb.save(dst)
    # 저장 뒤 재검사: 새 파일 다시 열어 채운 달·대조 달 모두 위하고와 같은지
    ws2 = openpyxl.load_workbook(dst).active
    bad = [(n, d) for n, rows in blocks(ws2).items() for d in plan(ws2, n, rows, wh[n])[1]]
    for line in report:
        print(line)
    print(f"채운 칸 {total_fill}개 → 원본에 저장 {dst} (백업 {bk})")
    print("재검사: " + ("위하고와 모두 같음" if not bad else f"다른 칸 {len(bad)}개 (위 '다름' 목록 — 원래 있던 값)"))
    print(f"Q열 합계식 빠진 달 붙임: {qfix or '없음'}, 회계 서식으로 바꾼 칸 {nfmt}개")
    print(f"[시간] 전체 {time.time() - t0:.0f}초 (위하고 읽기 {t_wh:.0f}초)")
    if a.fill_only or FIRM not in rs.FIRMS:   # ②③ 은 rs.FIRMS 에 연구원 계정·거래처 코드가 있는 회사만
        if not a.fill_only:
            print(f"{FIRM}: 연구원 분개 계정·거래처 코드(FIRMS) 없음 → 2·3단계 건너뜀")
        return
    # "연구원 급여 명세" 순서(2026-12-09 사용자 지시): ① 채우기 → ② 80400 분개 비교 → ③ 4대보험 82300 미리보기. 고치기(--apply)는 사람이 '실제 수정' 한 뒤 따로.
    print("── 2단계: 연구원 급여 분개(80400) 비교")
    slip_compare(a.xlsx)
    print("── 3단계: 연구원 4대보험 회사부담 82300 미리보기")
    ins_run(a.xlsx, list(range(2, datetime.date.today().month + 1)), False)
    print(f"[시간] 세 단계 합계 {time.time() - t0:.0f}초")


if __name__ == "__main__":
    main()
