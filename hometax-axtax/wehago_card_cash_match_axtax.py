# -*- coding: utf-8 -*-
"""홈택스 카드·현금영수증 ↔ 위하고 매입매출장 전표 대조 (매출: 월별 / 매입: 통합조회 기간 합계).

정해진 명령: "홈택스 카드·현금영수증과 위하고 전표 대조" → python -I wehago_card_cash_match_axtax.py

준비: ① "홈택스 조회해줘" 가 끝나 바탕화면\\홈택스_조회결과\\<상호>\\ 에 카드 .xls·현금영수증 .xlsx 가 있을 것
      ② 9333 크롬에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭 하나
사용:  python -I wehago_card_cash_match_axtax.py                 결과 폴더의 거래처 전부
       python -I wehago_card_cash_match_axtax.py --only 1234567890
       python -I wehago_card_cash_match_axtax.py --selftest     계산 부분만 점검 (크롬 안 씀)
기간:  홈택스_조회.json 의 card_year·card_from_q·card_to_q (예: 2026 3분기~4분기 → 7~12월)
저장:  홈택스_조회결과\\<상호>\\홈택스_위하고_대조.xls  (금액은 파일에만, 화면 출력은 일치/차이 건수만)

홈택스 쪽: 파일만 읽는다 (사이트 접속 없음). 옛 .xls 는 이 PC 의 엑셀로 임시 .xlsx 변환해 읽는다.
위하고 쪽: SmartA 회계 → 주요장부 → 매입매출장(SABK0116) → '조회'. 조회 때 오는 서버 응답(tab_search JSON)을 읽는다.
  - 기간은 화면 기본값(그 해 1/1 ~ 오늘). 요청 날짜를 바꾸지 않고, 필요한 달만 고른다.
  - 매출(ty_mth=1) 중 카드 = 17.카과·18.카면·19.카영, 현금 = 22.현과·23.현면·24.현영, 합계(mn_sum) 기준.
  - 달마다 상세 줄 합 = 서버 월계 줄(ty_col=1) 인지 맞춰 보고, 다르면 그 거래처는 값을 내지 않는다.
조회만 한다. 위하고 Esc 키는 쓰지 않는다. SmartA 탭은 끝나면 닫는다.
"""
import sys, os, re, json, time, random, argparse, tempfile, subprocess
import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
CDP = "http://127.0.0.1:9333"
OUT_ROOT = r"C:\Users\admin\Desktop\홈택스_조회결과"
RESULT_NAME = "홈택스_위하고_대조.xls"
CARD_FILE = "신용카드판매대행_신용카드제로페이매출.xls"
PG_FILE = "신용카드판매대행_판매결제대행매출.xls"
CARD_PNG = "신용카드판매대행매출.png"        # 카드 화면 조회가 끝났다는 표시
CASH_FILE = "현금영수증매출총액.xlsx"
CARD_TYPES, CASH_TYPES = {17, 18, 19}, {22, 23, 24}


class Fail(Exception):
    pass


# ---------- 홈택스 파일 읽기 ----------
def excel_convert(src, dst, fmt):
    """이 PC 의 엑셀로 src 를 dst 로 다시 저장한다 (fmt 51=.xlsx, 56=.xls). 파이썬 패키지를 늘리지 않으려고 쓴다."""
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{src}',0,$true);$w.SaveAs('{dst}',{fmt});$w.Close($false)}}finally{{$x.Quit()}}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=120)
    if not os.path.exists(dst):
        raise Fail(f"엑셀 변환 실패: {os.path.basename(src)} {r.stderr.strip()[:200]}")


def read_rows(path, tmp):
    if path.lower().endswith(".xls"):
        x = os.path.join(tmp, f"{abs(hash(path))}.xlsx")
        excel_convert(path, x, 51)
        path = x
    return [list(r) for r in openpyxl.load_workbook(path, data_only=True).active.iter_rows(values_only=True)]


def num(v):
    return int(str(v).replace(",", "")) if v not in (None, "") else 0


def month_of(v):
    d = re.sub(r"\D", "", str(v or ""))
    return f"{d[:4]}-{d[4:6]}" if len(d) == 6 else None


def monthly(rows, month_col, amount_col, total_label):
    """월 줄을 {YYYY-MM: 금액} 로 더하고, 표의 합계 줄과 맞는지 확인한다."""
    out, total = {}, None
    for r in rows:
        if len(r) <= max(month_col, amount_col):
            continue
        m = month_of(r[month_col])
        if m:
            out[m] = out.get(m, 0) + num(r[amount_col])
        elif any(str(c or "").replace(" ", "") == total_label for c in r[:month_col + 1]) and total is None:
            total = num(r[amount_col])
    if total is None:
        raise Fail(f"'{total_label}' 줄을 못 찾음")
    if total != sum(out.values()):
        raise Fail(f"월 줄 합이 '{total_label}' 줄과 다름 — 값을 내지 않음")
    return out


def col(rows, name):
    for r in rows[:5]:
        for i, c in enumerate(r):
            if str(c or "").strip() == name:
                return i
    raise Fail(f"'{name}' 열을 못 찾음")


def read_hometax(folder, tmp):
    """{'card': {월: 금액}, 'pg': ..., 'cash': ...} — 화면을 조회하지 않은 항목은 None, 파일이 없으면 {} (자료 없음으로 봄)."""
    res, note = {}, []
    if os.path.exists(os.path.join(folder, CARD_PNG)):
        for key, fname, amt in (("card", CARD_FILE, "매출액계"), ("pg", PG_FILE, "계")):
            p = os.path.join(folder, fname)
            if os.path.exists(p):
                rows = read_rows(p, tmp)
                res[key] = monthly(rows, col(rows, "승인년월"), col(rows, amt), "합계")
            else:
                res[key] = {}
                note.append(f"{fname} 없음(홈택스 자료 없음으로 봄)")
    else:
        res["card"] = res["pg"] = None
        note.append("홈택스 카드 화면 미조회")
    p = os.path.join(folder, CASH_FILE)
    if os.path.exists(p):
        rows = read_rows(p, tmp)
        res["cash"] = monthly(rows, col(rows, "거래년월"), col(rows, "총금액"), "총합계")
    else:
        res["cash"] = None
        note.append("홈택스 현금영수증 미조회")
    return res, note


# ---------- 위하고 ----------
def verify_wehago(rows):
    """매출·매입 모두 달마다 상세 줄 합 = 서버 월계 줄(ty_col=1) 인지. 다르면 Fail."""
    for r in rows:
        if r.get("ty_col") == 1:
            m, t = month_of(r.get("dm_gubun")), r.get("ty_mth")
            s = sum(x["mn_sum"] or 0 for x in rows
                    if x.get("ty_col") is None and x.get("ty_mth") == t and month_of(x.get("dm_gubun")) == m)
            if round(s) != round(r["mn_sum"] or 0):
                raise Fail(f"위하고 {m} {'매출' if t == 1 else '매입'} 상세 합이 월계와 다름 — 값을 내지 않음")


def sum_wehago(rows, months):
    """매입매출장 응답 줄 → 매출 {'card': {월: 합계}, 'cash': {...}}."""
    verify_wehago(rows)
    det = [r for r in rows if r.get("ty_col") is None and r.get("ty_mth") == 1]
    out = {"card": dict.fromkeys(months, 0), "cash": dict.fromkeys(months, 0)}
    for r in det:
        m, t = month_of(r.get("dm_gubun")), r.get("ty_mth2")
        key = "card" if t in CARD_TYPES else "cash" if t in CASH_TYPES else None
        if key and m in months:
            out[key][m] += round(r["mn_sum"] or 0)
    return out


def sum_wehago_purchase(rows, months):
    """매입(ty_mth=2) 57.카과 / 61.현과 의 기간 합 → {'card': [공급가액, 세액], 'cash': [...]}. verify_wehago 를 먼저 거친 rows."""
    out = {"card": [0, 0], "cash": [0, 0]}
    for r in rows:
        if r.get("ty_col") is None and r.get("ty_mth") == 2 and month_of(r.get("dm_gubun")) in months:
            key = {57: "card", 61: "cash"}.get(r.get("ty_mth2"))
            if key:
                out[key][0] += round(r["mn_mnam"] or 0)
                out[key][1] += round(r["mn_vat"] or 0)
    return out


def tonghap_months(cond, kind):
    """통합조회 조건('2026년 2기 확정')·신고유형 → 조회된 달 목록. 홈택스 화면 안내문의 기간 규칙 그대로."""
    m = re.fullmatch(r"(\d{4})년 ([12])기 (예정\+확정|예정|확정)", cond)
    if not m:
        raise Fail(f"통합조회 조건을 못 읽음: {cond!r}")
    y, ki, rtn = m.group(1), int(m.group(2)), m.group(3)
    if "간이" in kind:   # 간이: 예정 = 상반기 6개월, 확정 = 연간 12개월
        rng = range(1, 7) if rtn == "예정" else range(1, 13)
    else:
        s = 1 if ki == 1 else 7
        rng = {"예정": range(s, s + 3), "확정": range(s + 3, s + 6), "예정+확정": range(s, s + 6)}[rtn]
    return [f"{y}-{i:02d}" for i in rng]


def read_tonghap(folder, tmp):
    """통합조회.xlsx → {'cond', 'kind', 'card': [공급가액, 세액], 'cash': [...]} (매입 항목만). 파일이 없으면 None."""
    p = os.path.join(folder, "통합조회.xlsx")
    if not os.path.exists(p):
        return None
    rows = [[re.sub(r"\s", "", str(c)) if c is not None else "" for c in r] for r in read_rows(p, tmp)]
    flat = [c for r in rows for c in r]
    if "매입항목" not in flat:
        raise Fail("통합조회.xlsx 에 '매입항목' 이 없음")
    cond = next(r[1] for r in rows if r[:1] == ["조회조건"])
    cond = re.sub(r"(\d{4})년(\d)기", r"\1년 \2기 ", cond)   # 공백을 지웠으니 되돌린다
    kind = flat[flat.index("신고유형") + 1]

    def after(label, nth):
        hits = [(r, i) for r in rows for i, c in enumerate(r) if c == label]
        if len(hits) <= nth:
            raise Fail(f"통합조회.xlsx 에서 '{label}' 줄을 못 찾음")
        r, i = hits[nth]
        vals = [num(c) for c in r[i + 1:] if re.fullmatch(r"-?[\d,]+", c)][:2]
        if len(vals) != 2:
            raise Fail(f"통합조회.xlsx '{label}' 공급가액·세액을 못 읽음")
        return vals
    # 현금영수증은 한 줄에 매출(왼쪽)·매입(오른쪽)이 같이 있다 → 두 번째 것이 매입
    return {"cond": cond, "kind": kind, "card": after("사업용신용카드", 0), "cash": after("현금영수증", 1)}


def pick_quick(main, label, name=None):
    """검색 결과 '회계'/'급여' 버튼. 같은 사업자번호에 회사가 여럿(예: 재단 + 비영리 사업장)이면 카드 글자에 name 이 든 것 하나."""
    btn = main.locator("button.btn_quick:visible", has_text=label)
    if btn.count() > 1 and name:
        hit = [i for i in range(btn.count()) if name in btn.nth(i).evaluate(
            "b => { let e = b; for (let k = 0; k < 6 && e.innerText.length < 40; k++) e = e.parentElement; return e.innerText.split('\\n')[0]; }")]
        if len(hit) == 1:
            return btn.nth(hit[0])
    return btn


def query_wehago(ctx, main, biz, name=None):
    if main.locator("input[type=password]").count():
        raise SystemExit("위하고 로그인 화면 — 멈춤 (사람이 로그인)")
    promo = main.locator("button.mainDialog2__close:visible")
    if promo.count():
        promo.first.click()
        main.wait_for_timeout(1000)
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz)
    box.press("Enter")
    main.wait_for_timeout(3000)
    btn = pick_quick(main, "회계", name)
    if btn.count() != 1:
        raise Fail(f"위하고 검색 결과 '회계' 버튼 {btn.count()}개")
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded")
        sa.wait_for_timeout(6000)
        if sa.locator("input[type=password]").count():
            raise SystemExit("SmartA 로그인 화면 — 멈춤")
        promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
        if promo.count():
            promo.first.click()
            sa.wait_for_timeout(1000)
        sa.locator("a#menu_3").first.click()
        sa.wait_for_timeout(1500)
        sa.locator("a#SABK0116.text_link").first.click()
        sa.wait_for_timeout(5000)
        with sa.expect_response(lambda r: "/smarta/sabk0116/tab_search" in r.url, timeout=30000) as ri:
            sa.locator("button:visible:has-text('조회')").first.click()
        resp = ri.value
        if resp.status != 200:
            raise Fail(f"위하고 매입매출장 응답 오류 {resp.status}")
        post = dict(x.split("=", 1) for x in (resp.request.post_data or "").split("&") if "=" in x)
        return resp.json()["result"], post
    finally:
        sa.close()


# ---------- 대조·저장 ----------
def build_rows(months, ht, wh):
    def g(d, m):
        return None if d is None else d.get(m, 0)
    rows = []
    for m in months:
        card, pg, cash = g(ht["card"], m), g(ht["pg"], m), g(ht["cash"], m)
        ht_card = None if card is None else card + pg
        rows.append([m, card, pg, ht_card, wh["card"][m], None if ht_card is None else ht_card - wh["card"][m],
                     cash, wh["cash"][m], None if cash is None else cash - wh["cash"][m]])
    return rows


HEAD = ["월", "홈택스 신용카드(매출액계)", "홈택스 판매대행(계)", "홈택스 카드 합", "위하고 카드(17·18·19)", "카드 차이",
        "홈택스 현금영수증(총금액)", "위하고 현금(22·23·24)", "현금 차이"]


def build_purchase_rows(th, wp):
    rows = []
    for key, label, wlabel in (("card", "사업용 신용카드", "57.카과"), ("cash", "현금영수증", "61.현과")):
        h, w = th[key], wp[key]
        rows.append([label, h[0], h[1], wlabel, w[0], w[1], h[0] - w[0], h[1] - w[1]])
    return rows


def save_result(folder, name, months_out, notes, tmp, purchase=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "대조"
    ws.append([f"{name} — 홈택스 카드·현금영수증 vs 위하고 매입매출장(매출), 합계(공급대가) 기준"])
    ws.append(HEAD)
    for r in months_out:
        ws.append(r)
    ws.append([])
    if purchase:
        title, prow = purchase
        ws.append([title])
        ws.append(["매입", "홈택스 공급가액", "홈택스 세액", "위하고 유형", "위하고 공급가액", "위하고 세액", "공급가액 차이", "세액 차이"])
        for r in prow:
            ws.append(r)
        ws.append(["홈택스 매입은 통합조회의 '공제대상 금액만' 이다 (화면 안내문). 사업용카드로 등록 안 된 카드·불공제분은 위하고에만 있을 수 있다."])
        ws.append([])
    ws.append(["차이 = 홈택스 - 위하고. 빈칸은 조회하지 않은 항목. 위하고는 매입매출장 서버 응답에서 읽음(월계와 맞춰 봄)."])
    for n in notes:
        ws.append([n])
    for c in "ABCDEFGHI":
        ws.column_dimensions[c].width = 18
    for row in ws.iter_rows(min_row=3):
        for c in row[1:]:
            c.number_format = "#,##0"
    x = os.path.join(tmp, "result.xlsx")
    wb.save(x)
    dst = os.path.join(folder, RESULT_NAME)
    if os.path.exists(dst):
        os.remove(dst)
    excel_convert(x, dst, 56)
    return dst


def load_config():
    cfg = json.load(open(os.path.join(HERE, "홈택스_조회.json"), encoding="utf-8"))
    y, qf, qt = cfg["card_year"], int(cfg["card_from_q"][0]), int(cfg["card_to_q"][0])
    return cfg, y, [f"{y}-{m:02d}" for m in range(qf * 3 - 2, qt * 3 + 1)]


def name_to_biz(list_path):
    ws = openpyxl.load_workbook(list_path, read_only=True, data_only=True).active
    out = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if len(biz) == 10:
            out.setdefault(str(r[2] or "").strip(), []).append(biz)
    return out


def selftest():
    rows = [{"ty_mth": 1, "ty_mth2": 17, "dm_gubun": "202607", "mn_sum": 1100.0},
            {"ty_mth": 1, "ty_mth2": 22, "dm_gubun": "202607", "mn_sum": 550.0},
            {"ty_mth": 1, "ty_mth2": 14, "dm_gubun": "202607", "mn_sum": 99.0},
            {"ty_mth": 2, "ty_mth2": 57, "dm_gubun": "202607", "mn_sum": 77.0},
            {"ty_mth": 1, "ty_mth2": 17, "dm_gubun": "202606", "mn_sum": 5.0},
            {"ty_mth": 1, "ty_col": 1, "dm_gubun": "202607", "mn_sum": 1749.0}]
    w = sum_wehago(rows, ["2026-07", "2026-08"])
    assert w == {"card": {"2026-07": 1100, "2026-08": 0}, "cash": {"2026-07": 550, "2026-08": 0}}, w
    try:
        sum_wehago(rows[:-1] + [dict(rows[-1], mn_sum=1.0)], ["2026-07"])
        raise AssertionError("월계 불일치를 못 잡음")
    except Fail:
        pass
    t = [["순번", "승인년월", "매출액계"], ["합계", "합계", "1,500"], [1, "2026-07", "1,000"], [2, "202608", 500]]
    assert monthly(t, 1, 2, "합계") == {"2026-07": 1000, "2026-08": 500}
    try:
        monthly(t[:3], 1, 2, "합계")
        raise AssertionError("합계 불일치를 못 잡음")
    except Fail:
        pass
    ht = {"card": {"2026-07": 1000}, "pg": {"2026-07": 100}, "cash": None}
    r = build_rows(["2026-07"], ht, w)[0]
    assert r[3] == 1100 and r[5] == 0 and r[6] is None and r[8] is None, r
    assert tonghap_months("2026년 2기 확정", "일반") == ["2026-10", "2026-11", "2026-12"]
    assert tonghap_months("2026년 2기 예정+확정", "법인") == [f"2026-{m:02d}" for m in range(7, 13)]
    assert tonghap_months("2026년 1기 확정", "간이") == [f"2026-{m:02d}" for m in range(1, 13)]
    prow = [{"ty_mth": 2, "ty_mth2": 57, "dm_gubun": "202610", "mn_mnam": 100.0, "mn_vat": 10.0, "mn_sum": 110.0},
            {"ty_mth": 2, "ty_mth2": 61, "dm_gubun": "202611", "mn_mnam": 50.0, "mn_vat": 5.0, "mn_sum": 55.0},
            {"ty_mth": 2, "ty_mth2": 57, "dm_gubun": "202609", "mn_mnam": 9.0, "mn_vat": 1.0, "mn_sum": 10.0},
            {"ty_mth": 2, "ty_mth2": 51, "dm_gubun": "202610", "mn_mnam": 7.0, "mn_vat": 0.7, "mn_sum": 7.7}]
    assert sum_wehago_purchase(prow, ["2026-10", "2026-11", "2026-12"]) == {"card": [100, 10], "cash": [50, 5]}
    with tempfile.TemporaryDirectory() as t:   # 통합조회.xlsx 모양(write_xlsx 가 만드는 줄 배치)을 흉내 낸다
        wb = openpyxl.Workbook()
        for r in (["조회조건", "2026년 2기 확정"], ["사업자기본사항", "신고유형", "일반"],
                  ["매출항목", "현금영수증", "조회", "1,000", "10", "매입항목", "현금영수증", "조회", "200", "20"],
                  [None, None, None, None, None, None, "사업용 신용카드", "조회", "300", "30"]):
            wb.active.append(r)
        wb.save(os.path.join(t, "통합조회.xlsx"))
        th = read_tonghap(t, t)
    assert th == {"cond": "2026년 2기 확정", "kind": "일반", "card": [300, 30], "cash": [200, 20]}, th
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", help="사업자번호 10자리 하나")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()

    cfg, year, months = load_config()
    biz_of = name_to_biz(cfg["list"])
    targets = []
    for name in sorted(os.listdir(OUT_ROOT)):
        folder = os.path.join(OUT_ROOT, name)
        if not os.path.isdir(folder):
            continue
        bizs = biz_of.get(name, [])
        if a.only and a.only not in bizs:
            continue
        targets.append((name, folder, bizs))
    print(f"기간 {months[0]} ~ {months[-1]}, 대상 {len(targets)}곳")

    from playwright.sync_api import sync_playwright
    ok = fail = 0
    with sync_playwright() as p, tempfile.TemporaryDirectory() as tmp:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        for i, (name, folder, bizs) in enumerate(targets):
            if i:
                time.sleep(random.uniform(2, 5))
            try:
                if len(bizs) != 1:
                    raise Fail(f"명단에서 사업자번호를 하나로 못 정함 ({len(bizs)}개)")
                ht, notes = read_hometax(folder, tmp)
                rows, post = query_wehago(ctx, mains[0], bizs[0])
                if post.get("ym_insa") != year:
                    raise Fail(f"SmartA 회계연도({post.get('ym_insa')})가 {year} 이 아님 — 사람이 기수를 바꾼 뒤 다시")
                end = month_of(post.get("dm_fndend", "")[:6])
                late = [m for m in months if m > end]
                if late:
                    notes.append(f"위하고 조회기간이 {end} 까지라 {late[0]}~ 은 위하고 0으로 나옴")
                wh = sum_wehago(rows, months)
                out = build_rows(months, ht, wh)
                th, purchase, pmsg = read_tonghap(folder, tmp), None, "매입: 통합조회.xlsx 없음(대조 안 함)"
                if th:
                    if th["cond"] != f"{cfg['tonghap_year']}년 {cfg['tonghap_ki']} {cfg['tonghap_rtn']}":
                        notes.append(f"통합조회.xlsx 조건({th['cond']})이 홈택스_조회.json 과 다름")
                    pm = tonghap_months(th["cond"], th["kind"])
                    if pm[-1] > end:
                        notes.append(f"매입: 위하고 조회기간이 {end} 까지라 그 뒤 달은 위하고에 빠짐")
                    if pm[-1] >= time.strftime("%Y-%m"):   # 통합조회 안내문: 사업용카드·현금영수증 매입은 분기가 끝난 뒤 직전분기 자료 제공
                        notes.append("매입: 홈택스는 분기가 끝난 뒤(카드는 다음 분기 15일경) 자료를 주므로 이 기간 홈택스 값은 미완성일 수 있음")
                    prow = build_purchase_rows(th, sum_wehago_purchase(rows, pm))
                    purchase = (f"매입 — 홈택스 통합조회 {th['cond']}({th['kind']}) = {pm[0]} ~ {pm[-1]} 합계", prow)
                    pmsg = "매입: 차이 " + ", ".join(f"{r[0]} {'있음' if r[6] or r[7] else '없음'}" for r in prow)
                save_result(folder, name, out, notes, tmp, purchase)
                diff = [r[0] for r in out if (r[5] or 0) != 0 or (r[8] or 0) != 0]
                print(f"[{name}] 저장. 매출 차이 있는 달 {len(diff)}개 {diff} / {pmsg}" + (f" / {'; '.join(notes)}" if notes else ""))
                ok += 1
            except Fail as e:
                print(f"[{name}] 실패: {e}")
                fail += 1
    print(f"\n완료: 성공 {ok} / 실패 {fail} / 전체 {len(targets)}")


if __name__ == "__main__":
    main()
