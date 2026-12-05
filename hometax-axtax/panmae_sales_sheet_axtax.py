"""판매대행매출 사업장 매출집계 — 명령: "판매대행자료" (= "판매대행자료 작업해줘").
거래처가 이미 만든 매출집계 시트를 본보기로 같은 칸에 새 기간 값을 채우고, 저장 뒤 항상 재검사한다.

빠른 순서 (거래처 하나, 명단 = 작업폴더\\판매대행매출_사업장.xlsx):
  0) 기간(연도·기)과 거래처를 묻는다. 홈택스 로그인·화면 열기는 사람이 한다.
  1) 현금영수증 매출총액 화면 열림 →  python -I panmae_sales_sheet_axtax.py --year 2026 --ki 1 --firm "상호" --query cash
  2) 신용카드/판매대행 화면 열림   →  python -I panmae_sales_sheet_axtax.py --year 2026 --ki 1 --firm "상호" --query card
  3) 작성 + 재검사                 →  python -I panmae_sales_sheet_axtax.py --year 2026 --ki 1 --firm "상호"
     (홈택스 조회 전이면 --no-hometax: 홈택스 칸 비우고 회사자료만, 파일 이름 _홈택스빈칸)
  --firm 이 --src(김은정 거래처\\..\\YYYY년\\상호 중 매출집계 있는 폴더)·--hometax(홈택스_조회결과\\상호) 를 찾아 준다.
  python -I panmae_sales_sheet_axtax.py --selftest

재검사(verify, 저장 뒤 자동): 본보기와 수식·서식·병합 같음 / 엑셀 재계산 오류 없음 / 로그인 정보 칸 비움.
  같은 기간 작성본이면 값 다른 칸을 줄별로 보여 준다(금액은 안 적음). 실패하면 파일 이름을 _오류확인필요 로 바꾸고 멈춘다.
형식은 본보기 머리말로 자동 판별(LAYOUTS): 대동포장형(LAYOUT) · 배달앱형(LAYOUT_DL). 둘 다 아니면 멈춘다.
원본 파일은 읽기만 한다. 저장: --src 폴더\\<상호> 매출집계_자동_<YY>년<기>기.xlsx
"""
import sys, os, re, argparse, tempfile, datetime
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_card_cash_match_axtax import read_rows, excel_convert  # .xls 는 엑셀로 변환해서 읽음

sys.stdout.reconfigure(encoding="utf-8")
HT_FILES = {"card": "신용카드판매대행_신용카드제로페이매출.xls", "pg": "신용카드판매대행_판매결제대행매출.xls",
            "kind": "신용카드판매대행_매출자료구분별합계.xls", "cash": "현금영수증매출총액.xlsx"}

# 대동포장 매출집계 '26년 1기 확정' 시트의 칸 위치. (머리말 칸, 기대 글자) 로 본보기가 맞는지 먼저 확인한다.
LAYOUT = {
    "check": [("A25", "순번"), ("B25", "승인년월"), ("F25", "여신 조회"), ("K25", "순번"), ("L25", "승인분기"),
              ("K35", "거래년월"), ("M35", "총금액"), ("K44", "승인년월"), ("N44", "매출액계"), ("L2", "승인년월"),
              ("Q2", "판매(결제)대행업체 상호"), ("A35", "지급월"), ("A44", "지급월"), ("A50", "지급월"),
              ("A57", "부가세 신고기간"), ("A68", "부가세 신고기간"), ("A79", "매출인식일"), ("A3", "세금계산서")],
    "months_row": 2,           # B2:G2 '1월'..'6월'
    "tax_row": 3,              # 세금계산서 B3:G3 — 비움
    "card1": 27,               # A~H, 6줄 (G 는 수식)
    "card2_total": 45, "card2": 46,   # K~O (+Q45), 6줄 (P·Q 수식)
    "kind": (27, 4),           # K~O, 4줄
    "cash": 36, "cash_total": 42,     # K~P 6줄, K42 '상/하반기 합계' + L42 건수
    "pg_blocks": [(4, 6), (11, 6), (18, 4)],  # (시작줄, 줄수) — 업체는 그 블록 Q 칸 글자로 정한다
    "kg_card": 36, "kg_cash": (45, 2), "etc_rows": [(51, 3), (80, 4)],
    "naver": {"네이버페이": 58, "스마트스토어": 69},
    "titles": ["A1", "A56", "A67", "A78"],
}


def num(v):
    if v in (None, ""):
        return 0
    v = v if isinstance(v, (int, float)) else float(str(v).replace(",", ""))
    return int(v) if float(v).is_integer() else v


def ym(v):
    """'2026-01' / '202601' / '2026.01' / 2026.1(실수) / datetime → '2026-01'."""
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m")
    if isinstance(v, float):
        v = f"{v:.2f}"
    d = re.sub(r"\D", "", str(v or ""))
    return f"{d[:4]}-{d[4:6]}" if len(d) >= 6 and d[:2] == "20" else None


def col(rows, name):
    for r in rows[:4]:
        for i, c in enumerate(r):
            if str(c or "").strip() == name:
                return i
    raise SystemExit(f"'{name}' 열을 못 찾음 — 값을 내지 않음")


def data_rows(rows, mcol):
    return [r for r in rows if len(r) > mcol and ym(r[mcol])]


def total_row(rows, label="합계"):
    return next((r for r in rows if str(r[0] or "").strip() == label), None)


def pg_rows(rows):
    """판매대행 표 → [(월, 건수, 계, 신용카드, 기타, 업체)] — 합계 줄과 맞는지 확인."""
    out = [(ym(r[1]), num(r[2]), num(r[3]), num(r[4]), num(r[5]), str(r[6] or "").strip()) for r in data_rows(rows, 1)]
    tot = total_row(rows)
    if tot is None or round(num(tot[3])) != round(sum(x[2] for x in out)):
        raise SystemExit("홈택스 판매대행 줄 합이 '합계' 줄과 다름 — 값을 내지 않음")
    return out


def read_company(src):
    """{'kg_card': 줄들, 'kg_cash': 줄들, '네이버페이': 줄들, '스마트스토어': 줄들} — 머리말 줄 뺀 원자료 줄."""
    out = {}
    for fn in sorted(os.listdir(src)):
        if not fn.lower().endswith(".xlsx") or fn.startswith("~$") or "매출집계" in fn or "자료확인" in fn:
            continue
        rows = [list(r) for r in openpyxl.load_workbook(os.path.join(src, fn), data_only=True).active.iter_rows(values_only=True)]
        head = [str(c or "").replace("\n", "").replace(" ", "") for c in rows[0]] if rows else []
        if head[:1] == ["부가세신고기간"]:
            key = next((k for k in LAYOUT["naver"] if k in fn), None)
        elif head[:2] == ["지급월", "결제수단"]:
            key = "kg_cash" if any("현금" in str(r[1] or "") for r in rows[1:]) else "kg_card"
        else:
            key = None
        if key is None:
            print(f"  건너뜀(모르는 양식): {fn}")
            continue
        if key in out:
            raise SystemExit(f"같은 종류 회사자료가 둘 — {fn} (하나만 두고 다시)")
        out[key] = [r for r in rows[1:] if ym(r[0])]
    return out


# --no-hometax 때 쓰는 빈 홈택스 표 (머리말만) — 채우는 코드는 그대로 돌고 홈택스 칸은 비게 된다
EMPTY_HT = {
    "card": [["순번", "승인년월", "자료구분", "건수", "매출액계", "신용카드/기타결제", "구매전용/카드매출", "비과세금액"], ["합계", "", "", 0, 0, 0, 0, 0]],
    "pg": [["순번", "승인년월", "건수", "매출금액", "", "", "판매(결제)대행업체 상호"], ["", "", "", "계", "신용카드", "기타결제수단", ""], ["합계", "", 0, 0, 0, 0, ""]],
    "kind": [["순번", "승인분기", "자료구분", "건수", "매출액합계"], ["합계", "", "", 0, 0]],
    "cash": [["거래년월", "거래건수", "총금액", "공급가액", "세액", "봉사료"]],
}


def read_hometax(folder):
    tmp, out = tempfile.mkdtemp(), {}
    for k, fn in HT_FILES.items():
        p = os.path.join(folder, fn)
        if not os.path.exists(p):
            raise SystemExit(f"홈택스 파일 없음: {fn} — hometax_axtax.py card-sum / cash-sum 먼저")
        out[k] = read_rows(p, tmp)
    return out


def put(ws, row, col_letter, values):
    """col_letter 칸부터 오른쪽으로 values 를 넣는다 (None 은 비움). 수식 칸은 건드리지 않는다."""
    c0 = openpyxl.utils.column_index_from_string(col_letter)
    for i, v in enumerate(values):
        cell = ws.cell(row, c0 + i)
        if isinstance(cell.value, str) and cell.value.startswith("=") and cell.data_type == "f":
            continue
        cell.value = v


def by_month_rows(ws, start, n, months, src, mcol, fill):
    """월 순서대로 start 줄부터 n 줄: 그 달 원자료 줄이 있으면 fill(줄), 없으면 월만 남기고 비움."""
    m2r = {}
    for r in src:
        m = ym(r[mcol])
        if m in m2r:
            raise SystemExit(f"같은 달 줄이 둘 ({m}) — 본보기 칸에 못 넣음")
        m2r[m] = r
    extra = set(m2r) - set(months)
    if extra:
        print(f"  기간 밖 달은 뺌: {sorted(extra)}")
    for i in range(n):
        m = months[i] if i < len(months) else None
        r = m2r.get(m)
        fill(start + i, m, r)


def fill_daedong(ws, year, ki, ht, comp):
    ws.title = f"{str(year)[2:]}년 {ki}기 확정"
    m1 = 1 if ki == 1 else 7
    months = [f"{year}-{m:02d}" for m in range(m1, m1 + 6)]
    L = LAYOUT

    # 제목·월 머리
    for c in L["titles"]:
        ws[c].value = re.sub(r"\d{4}년", f"{year}년", re.sub(r"\d+-\d+월", f"{m1}-{m1 + 5}월", str(ws[c].value)))
    put(ws, L["months_row"], "B", [f"{m}월" for m in range(m1, m1 + 6)])
    put(ws, L["tax_row"], "B", [None] * 6)

    # 1) 홈택스 신용카드 (A27, K45·K46)
    card = ht["card"]
    cc = {k: col(card, k) for k in ("승인년월", "자료구분", "건수", "매출액계", "신용카드/기타결제", "비과세금액")}
    cards = data_rows(card, cc["승인년월"])
    tot = total_row(card)
    if tot is None or round(num(tot[cc["매출액계"]])) != round(sum(num(r[cc["매출액계"]]) for r in cards)):
        raise SystemExit("홈택스 신용카드 줄 합이 '합계' 줄과 다름 — 값을 내지 않음")

    def card1(row, m, r):
        v = [num(r[cc[k]]) for k in ("건수", "매출액계")] if r else [None, None]
        put(ws, row, "A", [str(row - L["card1"] + 1), m, "신용카드 자료" if m else None, v[0], v[1], v[1]])
        put(ws, row, "H", [num(r[cc["비과세금액"]]) if r else None])

    def card2(row, m, r):
        put(ws, row, "K", [m, "신용카드 자료" if m else None] +
            ([num(r[cc[k]]) for k in ("건수", "매출액계", "신용카드/기타결제")] if r else [None] * 3))

    by_month_rows(ws, L["card1"], 6, months, cards, cc["승인년월"], card1)
    by_month_rows(ws, L["card2"], 6, months, cards, cc["승인년월"], card2)
    put(ws, L["card2_total"], "M", [num(tot[cc[k]]) for k in ("건수", "매출액계", "신용카드/기타결제")])
    put(ws, L["card2_total"], "Q", [num(tot[cc["비과세금액"]])])

    # 판매(결제)대행 — 블록 Q 칸 업체 이름으로 나눠 월 순서대로
    pgs = pg_rows(ht["pg"])
    blocks = [(s, n, str(ws.cell(s, 17).value or "").strip()) for s, n in L["pg_blocks"]]
    unknown = {f for *_, f in pgs} - {f for *_, f in blocks}
    if unknown:
        raise SystemExit(f"본보기에 칸이 없는 판매대행 업체 {len(unknown)}곳 — 본보기 블록을 먼저 만들 것")
    for s, n, firm in blocks:
        mine = [(m, cnt, t, c, e) for m, cnt, t, c, e, f in pgs if f == firm]
        if len({x[0] for x in mine}) != len(mine):
            raise SystemExit(f"판매대행 같은 업체·같은 달 줄이 둘 — 멈춤")
        if len(mine) > n:
            raise SystemExit(f"판매대행 블록 {s}행 줄 수({n})보다 자료가 많음 — 멈춤")
        m2 = {x[0]: x for x in mine}
        for i in range(n):
            m = months[i] if n == 6 else (mine[i][0] if i < len(mine) else None)
            x = m2.get(m)
            put(ws, s + i, "K", [str(i + 1), m] + (list(x[1:]) if x else [None] * 4))

    # 매출자료구분별 합계 (K27~, 4줄)
    kind = ht["kind"]
    ks, kn = L["kind"]
    krows = sorted((r for r in kind if re.match(r"\d{4}-\d분기", str(r[1] or ""))), key=lambda r: ("신용카드" in str(r[2]), r[1]))  # 작성본 순서: 판매대행 먼저
    if len(krows) > kn:
        raise SystemExit("매출자료구분별 합계 줄이 본보기보다 많음 — 멈춤")
    for i in range(kn):
        r = krows[i] if i < len(krows) else None
        put(ws, ks + i, "K", [str(i + 1), r[1], r[2], num(r[3]), num(r[4])] if r else [None] * 5)

    # 현금영수증 매출내역누계 (K36~, K42)
    cash = ht["cash"]
    ca = {k: col(cash, k) for k in ("거래년월", "거래건수", "총금액", "공급가액", "세액", "봉사료")}

    def cash_fill(row, m, r):
        put(ws, row, "K", [datetime.datetime(int(m[:4]), int(m[5:]), 1) if m else None] +
            ([num(r[ca[k]]) for k in ("거래건수", "총금액", "공급가액", "세액", "봉사료")] if r else [None] * 5))

    crows = data_rows(cash, ca["거래년월"])
    by_month_rows(ws, L["cash"], 6, months, crows, ca["거래년월"], cash_fill)
    put(ws, L["cash_total"], "K", [("상반기" if ki == 1 else "하반기") + " 합계",
                                   sum(num(r[ca["거래건수"]]) for r in crows if ym(r[ca["거래년월"]]) in months)])

    # 2) 회사자료
    def raw(r, n):
        """회사자료 줄 n 칸 — '123,456' 같은 글자 숫자는 숫자로 (안 그러면 본보기 합계 수식에서 빠짐)."""
        r = (list(r[:n]) + [None] * n)[:n]
        return r[:1] + [num(v) if isinstance(v, str) and re.fullmatch(r"-?[\d,]+(\.\d+)?", v.strip()) else v for v in r[1:]]  # 첫 칸=월(2026.01) 은 글자 그대로

    def raw8(row, m, r):
        put(ws, row, "A", raw(r, 8) if r else [m, "신용카드" if m else None] + [None] * 6)

    by_month_rows(ws, L["kg_card"], 6, months, comp.get("kg_card", []), 0, raw8)
    s, n = L["kg_cash"]
    kc = comp.get("kg_cash", [])
    for i in range(n):
        put(ws, s + i, "A", raw(kc[i], 8) if i < len(kc) else [None] * 8)
    for s, n in L["etc_rows"]:
        for i in range(n):
            put(ws, s + i, "A", [None] * 8)
    for key, start in L["naver"].items():
        def nv(row, m, r):
            put(ws, row, "A", raw(r, 7) if r else [f"{m[:4]}.{m[5:]}" if m else None] + [None] * 6)
        by_month_rows(ws, start, 6, months, comp.get(key, []), 0, nv)
    missing = [k for k in ["kg_card", "kg_cash"] + list(L["naver"]) if k not in comp]
    return missing, "세금계산서 3행, 건별 A51, 쿠팡 A80"


# ---------- 배달앱형 (아침점심저녁 부천점 '2026 매출집계 1기 확정' 시트) ----------
LAYOUT_DL = {
    "check": [("A2", "순번"), ("B2", "승인분기"), ("A9", "순번"), ("B9", "승인년월"), ("F9", "여신조회"),
              ("A19", "순번"), ("G19", "판매(결제)대행업체 상호"), ("H19", "카드"), ("I19", "기타매출"),
              ("L19", "현금영수증"), ("M19", "즉시할인(판매)현금매출"), ("A52", "거래년월"), ("F52", "오픈마켓현,영")],
    "kind": (4, 4),            # A~E, 4줄 — 작성본 순서: 신용카드 먼저
    "card": 11,                # A~E + F(여신 = 홈택스 매출액계), 6줄
    "pg_blocks": [(20, 6, "배민"), (27, 6, "요기요"), (34, 6, "쿠팡"), (41, 6, None)],  # 업체 = 첫 줄 G 칸 글자
    "cash": 53, "cash_total": 59,     # A~E 6줄 (+F = 총금액), 59행 합계
    "pg_count": "C48",
    "secret": ["H2", "H3", "H4", "H6", "I6"],  # 작성본에 적힌 로그인 정보·주민번호 앞자리 — 새 파일엔 안 옮김(값은 읽지도 않음)
}


def sheet_rows(path, pick=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = pick(wb) if pick else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def month_sums(rows, hdr_i, mcol, kcol, amt):
    """{(월, 구분): 합} — mcol 이 날짜/일시 글자면 앞 7자리로 달을 본다."""
    out = {}
    h = rows[hdr_i]
    for r in rows[hdr_i + 1:]:
        if len(r) <= max(h.index(mcol), h.index(amt)):
            continue
        m = ym(str(r[h.index(mcol)])[:7]) if r[h.index(mcol)] is not None else None
        if m:
            k = (m, r[h.index(kcol)] if kcol else None)
            out[k] = out.get(k, 0) + num(r[h.index(amt)])
    return out


def read_delivery(src):
    """{'배민': {월: {'H','I','L'}}, '요기요': {...,'N'}, '쿠팡': {...,'M'}} — 작성본 숫자와 맞춰 본 계산식(2026-12-04)."""
    def one(word):
        c = [f for f in os.listdir(src) if word in f and f.endswith(".xlsx") and not f.startswith("~$")]
        if len(c) != 1:
            raise SystemExit(f"'{word}' 파일이 정확히 하나가 아님({len(c)}개) — 멈춤")
        return os.path.join(src, c[0])

    def hdr(rows, word):
        return next(i for i, r in enumerate(rows) if word in r)

    out = {}
    # 배민 매출상세 Sheet1: 매출구분별 '합계' — 카드매출 / 기타매출+기타매출(배민부담금액) / 현금매출
    rows = sheet_rows(one("배민매출상세"), lambda wb: wb["Sheet1"])
    s = month_sums(rows, hdr(rows, "매출구분"), "일자", "매출구분", "합계")
    out["배민"] = {m: {"H": s.get((m, "카드매출"), 0), "I": s.get((m, "기타매출"), 0) + s.get((m, "기타매출(배민부담금액)"), 0),
                     "L": s.get((m, "현금매출"), 0)} for m, _ in s}
    # 요기요 매출내역 Sheet1: 결제형태별 '주문금액', 기타는 요기요부담할인을 뺀다
    rows = sheet_rows(one("요기요_매출"), lambda wb: wb["Sheet1"])
    i = hdr(rows, "결제형태")
    s = month_sums(rows, i, "거래일시", "결제형태", "주문금액")
    disc = month_sums(rows, i, "거래일시", None, "요기요부담할인")
    g = lambda m, *ks: sum(s.get((m, k), 0) for k in ks)
    out["요기요"] = {m: {"H": g(m, "온라인_신용카드", "온라인_체크카드"),
                      "I": g(m, "온라인_휴대폰결제", "온라인_기타") - disc.get((m, None), 0),
                      "L": g(m, "현장_현금", "온라인_현금영수증"), "N": g(m, "현장_신용카드")} for m, _ in s}
    # 쿠팡: 이름에 '(' 없는 시트(받은 그대로), 판매 − 환불
    rows = sheet_rows(one("쿠팡.xlsx"), lambda wb: next(w for w in wb.worksheets if "(" not in w.title))
    h = rows[0]
    cp = {}
    for r in rows[1:]:
        if not isinstance(r[h.index("월")], (int, float)):
            continue
        mm = int(r[h.index("월")])
        d = cp.setdefault(mm, {"H": 0, "I": 0, "L": 0, "M": 0})
        for k, nm in (("H", "신용카드"), ("I", "기타"), ("L", "현금"), ("M", "즉시할인")):
            d[k] += num(r[h.index(f"{nm}(판매)")]) - num(r[h.index(f"{nm}(환불)")])
    out["쿠팡_월"] = cp   # '월' 칸은 숫자만 있어 연도는 채울 때 붙인다
    return out


def fill_delivery(ws, year, ki, ht, comp):
    L = LAYOUT_DL
    m1 = 1 if ki == 1 else 7
    months = [f"{year}-{m:02d}" for m in range(m1, m1 + 6)]
    ws.title = f"{year} 매출집계 {ki}기 확정"
    ws["A1"].value = re.sub(r"\d{4}년 \d기", f"{year}년 {ki}기", str(ws["A1"].value))
    for c in L["secret"]:
        ws[c].value = None

    def seq(row, col_letter, i):   # 순번: 작성본에 있던 칸만, 글자로
        return str(i) if ws[f"{col_letter}{row}"].value not in (None, "") else None

    # 매출자료구분별 합계
    ks, kn = L["kind"]
    krows = sorted((r for r in ht["kind"] if re.match(r"\d{4}-\d분기", str(r[1] or ""))), key=lambda r: ("신용카드" not in str(r[2]), r[1]))
    if len(krows) > kn:
        raise SystemExit("매출자료구분별 합계 줄이 본보기보다 많음 — 멈춤")
    for i in range(kn):
        r = krows[i] if i < len(krows) else None
        put(ws, ks + i, "A", [seq(ks + i, "A", i + 1), r[1], r[2], num(r[3]), num(r[4])] if r else [None] * 5)

    # 홈택스 신용카드 + 여신
    card = ht["card"]
    cc = {k: col(card, k) for k in ("승인년월", "건수", "매출액계")}

    def card_fill(row, m, r):
        v = [num(r[cc["건수"]]), num(r[cc["매출액계"]])] if r else [None, None]
        put(ws, row, "A", [seq(row, "A", row - L["card"] + 1), m, "신용카드 자료" if m else None, v[0], v[1], v[1]])

    by_month_rows(ws, L["card"], 6, months, data_rows(card, cc["승인년월"]), cc["승인년월"], card_fill)

    # 판매대행 블록: 홈택스 A~G + 회사자료 H·I·L·M·N
    pgs = pg_rows(ht["pg"])
    blocks = [(s, n, app, str(ws.cell(s, 7).value or "").strip()) for s, n, app in L["pg_blocks"]]
    unknown = {f for *_, f in pgs} - {f for *_, f in blocks}
    if unknown:
        raise SystemExit(f"본보기에 칸이 없는 판매대행 업체 {len(unknown)}곳 — 본보기 블록을 먼저 만들 것")
    cp = {f"{year}-{m:02d}": v for m, v in comp["쿠팡_월"].items()}
    hseq = {(ym(r[1]), str(r[6] or "").strip()): str(r[0]).strip() for r in ht["pg"] if ym(r[1] if len(r) > 1 else None)}  # 작성본 순번 = 홈택스 표 순번
    for s, n, app, firm in blocks:
        mine = {m: x for m, *x, f in [(r[0], r[1], r[2], r[3], r[4], r[5]) for r in pgs] if f == firm}
        cdata = cp if app == "쿠팡" else comp.get(app, {})
        for i in range(n):
            m = months[i]
            x = mine.get(m)
            put(ws, s + i, "A", [hseq.get((m, firm)) if ws[f"A{s + i}"].value not in (None, "") else None, m] + (list(x) + [firm] if x else [None] * 4 + [firm if ws.cell(s + i, 7).value else None]))
            if app:
                c = cdata.get(m, {})
                for k in ("H", "I", "L", "M", "N"):
                    if ws[f"{k}{s + i}"].data_type != "f" and (k in c or ws[f"{k}{s + i}"].value is not None):
                        ws[f"{k}{s + i}"].value = (c.get(k) or None)
            else:
                for k in ("H", "I", "L", "M"):   # 원자료 없음 — 사람이 채움
                    ws[f"{k}{s + i}"].value = None
    ws[L["pg_count"]].value = sum(r[1] for r in pgs if r[0] in months)

    # 현금영수증 누계 (+F 오픈마켓현영 = 총금액, 작성본도 6달 모두 같았음)
    cash = ht["cash"]
    ca = {k: col(cash, k) for k in ("거래년월", "거래건수", "총금액", "공급가액", "세액")}
    crows = data_rows(cash, ca["거래년월"])

    def cash_fill(row, m, r):
        v = [num(r[ca[k]]) for k in ("거래건수", "총금액", "공급가액", "세액")] if r else [None] * 4
        put(ws, row, "A", [datetime.datetime(int(m[:4]), int(m[5:]), 1)] + v + [v[1]])

    by_month_rows(ws, L["cash"], 6, months, crows, ca["거래년월"], cash_fill)
    inp = [r for r in crows if ym(r[ca["거래년월"]]) in months]
    put(ws, L["cash_total"], "A", [("상반기" if ki == 1 else "하반기") + " 합계"] +
        [sum(num(r[ca[k]]) for r in inp) for k in ("거래건수", "총금액", "공급가액", "세액")])
    return [k for k in ("배민", "요기요") if not comp.get(k)] + ([] if comp["쿠팡_월"] else ["쿠팡"]), \
        "신한은행 블록 회사자료(H·I·L·M), 로그인 정보 칸(H2~I6)"


LAYOUTS = [("대동포장형", LAYOUT, read_company, fill_daedong), ("배달앱형", LAYOUT_DL, read_delivery, fill_delivery)]


def open_template(tpl, sheet):
    wb = openpyxl.load_workbook(tpl)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    for other in [w for w in wb.worksheets if w is not ws]:
        wb.remove(other)
    for name, lay, reader, filler in LAYOUTS:
        if all(str(ws[c].value or "").strip() == want for c, want in lay["check"]):
            return wb, ws, name, reader, filler
    raise SystemExit("본보기 시트가 아는 형식(대동포장형·배달앱형)과 다름 — 그 거래처 LAYOUT 을 먼저 만들 것, 멈춤")


def selftest():
    assert ym(2026.1) == "2026-10" and ym("2026.01") == "2026-01" and ym("202603") == "2026-03" and ym("합계") is None
    assert ym(datetime.datetime(2026, 4, 1)) == "2026-04"
    assert num("1,234") == 1234 and num(None) == 0 and isinstance(num("10"), int)
    rows = [["순번", "승인년월", "건수", "매출금액"], ["합계", "", "3", "30", "20", "10", ""],
            ["1", "202601", "1", "10", "10", "0", "네이버파이낸셜 주식회사"], ["2", "202602", "2", "20", "10", "10", "케이지"]]
    assert [x[2] for x in pg_rows(rows)] == [10, 20]
    rows[1][3] = "31"
    try:
        pg_rows(rows)
        raise AssertionError("합계 불일치를 못 잡음")
    except SystemExit:
        pass
    print("selftest ok")


# ---------- 저장 뒤 재검사 (항상) ----------
LIST_XLSX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "판매대행매출_사업장.xlsx")
CLIENT_ROOT = r"C:\Users\admin\Desktop\1. 김은정 거래처"
HT_ROOT = r"C:\Users\admin\Desktop\홈택스_조회결과"
SECRET_CELLS = {"배달앱형": LAYOUT_DL["secret"]}


def verify(out, tpl, sheet, kind):
    """저장본을 다시 열어 ①본보기와 수식·서식·병합이 같은지 ②엑셀 재계산 오류(#VALUE! 등)가 없는지
    ③로그인 정보 칸이 비었는지 ④본보기가 같은 기간이면 값이 다른 칸을 줄별로 보인다. 문제(①~③)가 있으면 False."""
    t = openpyxl.load_workbook(tpl)
    t = t[sheet] if sheet else t.worksheets[0]
    o = openpyxl.load_workbook(out).worksheets[0]
    bad = []
    if sorted(map(str, t.merged_cells.ranges)) != sorted(map(str, o.merged_cells.ranges)):
        bad.append("병합 다름")
    f = [c.coordinate for r in t.iter_rows() for c in r if c.data_type == "f" and o[c.coordinate].value != c.value]
    s = [c.coordinate for r in t.iter_rows() for c in r
         if (c.fill.fgColor.rgb, c.number_format, c.font.b) != (o[c.coordinate].fill.fgColor.rgb, o[c.coordinate].number_format, o[c.coordinate].font.b)]
    if f: bad.append(f"수식 다른 칸 {f[:8]}")
    if s: bad.append(f"서식 다른 칸 {s[:8]}")
    if any(o[c].value not in (None, "") for c in SECRET_CELLS.get(kind, [])):
        bad.append("로그인 정보 칸이 비어 있지 않음")
    tmp = os.path.join(tempfile.mkdtemp(), "recalc.xlsx")
    excel_convert(out, tmp, 51)    # 엑셀로 다시 계산한 값
    ov = openpyxl.load_workbook(tmp, data_only=True).worksheets[0]
    err = [c.coordinate for r in ov.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("#") and c.value.endswith(("!", "?", "A"))]
    if err: bad.append(f"엑셀 계산 오류 칸 {err[:8]}")
    print("재검사:", "통과 (수식·서식·병합 같음, 계산 오류 없음" + (", 로그인 정보 칸 비움" if kind in SECRET_CELLS else "") + ")" if not bad else "문제 — " + " / ".join(bad))
    if t.title.strip() == o.title.strip():   # 같은 기간 작성본이면 값까지 맞춰 본다
        tv = openpyxl.load_workbook(tpl, data_only=True)
        tv = tv[sheet] if sheet else tv.worksheets[0]

        def nv(v):
            if isinstance(v, datetime.datetime): return v.strftime("%Y-%m")
            if isinstance(v, str) and re.fullmatch(r"-?[\d,]+(\.\d+)?", v.strip()): v = float(v.replace(",", ""))
            if isinstance(v, (int, float)): return round(v)
            return str(v).strip() or None if v is not None else None
        rows = {}
        for r in range(1, max(tv.max_row, ov.max_row) + 1):
            for c in range(1, max(tv.max_column, ov.max_column) + 1):
                a, b = nv(tv.cell(r, c).value), nv(ov.cell(r, c).value)
                if a != b and not (a in (None, 0) and b in (None, 0)) and tv.cell(r, c).coordinate not in SECRET_CELLS.get(kind, []):
                    rows.setdefault(r, []).append(tv.cell(r, c).coordinate)
        print(f"  같은 기간 작성본과 값 다른 칸 {sum(map(len, rows.values()))}개 (금액은 안 적음):")
        for r, cs in rows.items():
            print(f"    {r}행: {' '.join(cs[:10])}{' …' if len(cs) > 10 else ''}")
    return not bad


# ---------- 한 명령으로: 명단에서 사업자번호·폴더 찾기, 홈택스 조회 ----------
def firm_bizno(firm):
    ws = openpyxl.load_workbook(LIST_XLSX, read_only=True).active
    hit = [re.sub(r"\D", "", str(r[2])) for r in ws.iter_rows(min_row=2, values_only=True) if str(r[1] or "").strip() == firm]
    if len(hit) != 1 or len(hit[0]) != 10:
        raise SystemExit(f"명단(판매대행매출_사업장.xlsx)에 그 상호가 정확히 한 줄이 아님({len(hit)}) — 멈춤")
    return hit[0]


def find_src(firm, year):
    """김은정 거래처 아래 '{year}년' 경로 중 폴더 이름에 상호가 든 것 — 본보기 매출집계가 든 폴더가 정확히 하나여야 함."""
    key = re.sub(r"\(주\)|주식회사|\s", "", firm)
    c = [dp for dp, dn, fn in os.walk(CLIENT_ROOT) if f"{year}년" in dp and key in re.sub(r"\(주\)|주식회사|\s", "", os.path.basename(dp))
         and any("매출집계" in f.replace(" ", "") and "_자동" not in f and f.endswith(".xlsx") and not f.startswith("~$") for f in fn)]
    if len(c) != 1:
        raise SystemExit(f"'{firm}' {year}년 폴더 중 본보기 매출집계가 든 곳이 정확히 하나가 아님({len(c)}) — --src 로 지정")
    return c[0]


def query(what, firm, year, ki):
    """hometax_axtax.py 로 조회 (화면은 사람이 먼저 연다). card = 신용카드/판매대행 그 기의 두 분기, cash = 현금영수증 전체."""
    import subprocess
    q = ["1분기", "2분기"] if ki == 1 else ["3분기", "4분기"]
    args = (["card-sum", "--year", str(year), "--from-q", q[0], "--to-q", q[1]] if what == "card"
            else ["cash-sum", "--year", str(year), "--quarter", "전체"])
    here = os.path.dirname(os.path.abspath(__file__))
    return subprocess.call([sys.executable, "-I", os.path.join(here, "hometax_axtax.py")] + args +
                           ["--redo", "--biz-no", firm_bizno(firm), "--name", firm])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--year", type=int)
    ap.add_argument("--ki", type=int, choices=[1, 2])
    ap.add_argument("--firm", help="명단 상호 — 주면 --src(김은정 거래처\\..\\YYYY년\\상호)·--hometax(홈택스_조회결과\\상호)를 찾아 씀")
    ap.add_argument("--query", choices=["card", "cash"], help="홈택스 조회만 (--firm 필요, 화면은 사람이 먼저 연다)")
    ap.add_argument("--src", help="회사자료 xlsx 가 있는 거래처 부가세 폴더")
    ap.add_argument("--hometax", help="hometax_axtax.py 가 받은 거래처 폴더 (홈택스_조회결과\\상호)")
    ap.add_argument("--template", help="본보기 매출집계.xlsx (기본: --src 폴더에서 이름에 '매출집계' 가 있고 '_자동' 이 없는 파일)")
    ap.add_argument("--sheet", help="본보기 시트 이름 (기본: 첫 시트)")
    ap.add_argument("--name", help="상호 (기본: --firm 또는 --src 폴더 이름)")
    ap.add_argument("--no-hometax", action="store_true", help="홈택스 조회 전: 홈택스 칸은 비우고 회사자료만 (파일 이름에 _홈택스빈칸)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not (a.year and a.ki):
        ap.error("--year --ki 필요")
    if a.query:
        if not a.firm:
            ap.error("--query 는 --firm 필요")
        sys.exit(query(a.query, a.firm, a.year, a.ki))
    if a.firm:
        a.src = a.src or find_src(a.firm, a.year)
        a.hometax = a.hometax or os.path.join(HT_ROOT, a.firm)
        a.name = a.name or a.firm
    if not (a.src and (a.hometax or a.no_hometax)):
        ap.error("--firm 또는 --src·--hometax 필요")
    tpl = a.template
    if not tpl:
        c = [f for f in os.listdir(a.src) if "매출집계" in f.replace(" ", "") and "_자동" not in f and f.endswith(".xlsx") and not f.startswith("~$")]
        if len(c) != 1:
            raise SystemExit(f"본보기 매출집계 파일이 정확히 하나가 아님({len(c)}개) — --template 로 지정")
        tpl = os.path.join(a.src, c[0])
    wb, ws, kind, reader, filler = open_template(tpl, a.sheet)
    comp = reader(a.src)
    ht = EMPTY_HT if a.no_hometax else read_hometax(a.hometax)
    missing, blank = filler(ws, a.year, a.ki, ht, comp)
    name = a.name or os.path.basename(os.path.normpath(a.src))
    out = os.path.join(a.src, f"{name} 매출집계_자동_{str(a.year)[2:]}년{a.ki}기{'_홈택스빈칸' if a.no_hometax else ''}.xlsx")
    wb.save(out)
    print("본보기:", os.path.basename(tpl), "/", ws.title, "/", kind)
    print("회사자료 없음:", ", ".join(missing) or "-")
    print("비운 칸(사람이 채움):", blank)
    print("저장:", out)
    if not verify(out, tpl, a.sheet, kind):
        bad = out[:-5] + "_오류확인필요.xlsx"
        os.replace(out, bad)
        raise SystemExit(f"재검사 실패 — 파일 이름을 바꿔 둠: {bad}")


if __name__ == "__main__":
    main()