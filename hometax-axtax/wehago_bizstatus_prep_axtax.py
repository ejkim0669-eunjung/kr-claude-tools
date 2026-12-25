# -*- coding: utf-8 -*-
"""명령: "사업장현황 준비" (2026-12-22, 읽기만, 화면지도 섹션 68) — 면세 개인사업자 사업장현황신고(기한 2027-02-10) 작업할 내역 + 거래처 요청자료.
대상 = 작년·재작년 사업장현황 제출내역 엑셀(SRC)의 사업자번호(담당거래처 명단의 개인사업자는 모두 과세라 명단으로는 못 고름 — 2026-12-22 확인).
위하고에 회계 회사가 있으면 wehago_book_check_axtax.read_firm 으로 매입매출장·일반전표·시산표를 읽어(같은 날 자료는 다시 안 읽음)
  가. 수입금액 구성(매출 유형별·수익 계정별)  나. 월별 매출(빈 달)  다. 매입 유형별(사업장현황 매입 칸)·확인할 매입 줄  라. 빠진 자료
를 회사 시트에, 요청자료(금액 없음)를 '요청자료' 시트에 → 바탕화면 '사업장현황_2026귀속_준비_YYYYMMDD.xlsx' 하나.
위하고 장부가 없는 곳(주택임대 개인)은 작년 폴더(2.개인\\2025년\\2025년 귀속 사업장현황신고\\<이름…>)·올해 폴더(2.개인\\2026년\\<이름…>)에 있는 파일 종류로 요청자료를 정한다.
사용: python -I wehago_bizstatus_prep_axtax.py --read [--redo]    위하고 읽기 + 엑셀
      python -I wehago_bizstatus_prep_axtax.py                     받은 자료로 엑셀만(브라우저 안 씀)
      python -I wehago_bizstatus_prep_axtax.py --selftest
플레이모도클럽·정자점 제외. 화면에는 금액·상호를 찍지 않는다(엑셀에만)."""
import sys, os, re, json, glob, argparse, datetime, collections, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import axtax_common as cm

Y = 2026
DUE = "2027-02-10"
PERSONAL = r"C:\Users\admin\Desktop\1. 김은정 거래처\2.개인"
SRC = [os.path.join(PERSONAL, r"2025년\2025년 귀속 사업장현황신고\2025년귀속 사업장현황 제출내역조회결과 =김은정_20260127.xls"),
       os.path.join(PERSONAL, r"2025년\2025년 귀속 사업장현황신고\2024년 귀속 사업장현황신고내역.xls")]
LAST_DIR = os.path.join(PERSONAL, r"2025년\2025년 귀속 사업장현황신고")
THIS_DIR = os.path.join(PERSONAL, f"{Y}년")
HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "debug_explore", "사업장현황", "자료")
BOOK = os.path.join(HERE, "debug_explore", "장부점검", "자료")   # 장부 점검이 같은 날 읽은 자료가 있으면 그대로 씀
EXCLUDE = ("플레이모도",)
MEDICAL = re.compile(r"의원|병원|안과|치과|한의원|의료")
# 매입매출장 ty_mth2 → 사업장현황신고서 칸 (매출: 수입금액 구성 / 매입: 매입금액 칸)
SALE_COL = {13: "계산서 발행", 17: "신용카드(과세)", 18: "신용카드", 19: "신용카드", 22: "현금영수증(과세)", 23: "현금영수증",
            14: "건별(과세)", 20: "기타(면세 건별)", 11: "세금계산서 발행", 12: "영세율"}
BUY_COL = {51: "세금계산서 수취", 53: "계산서 수취", 54: "세금계산서 수취(불공제)", 57: "신용카드 매입", 58: "신용카드 매입(면세)",
           61: "현금영수증 매입", 62: "현금영수증 매입(면세)", 55: "수입", 52: "영세율 수취"}
BIG = 1_000_000   # 확인할 매입: 이 금액 넘는 줄(자산·개인 사용 확인 — 짐작 기준)
YEL = PatternFill("solid", fgColor="FFF2CC")
B = Font(bold=True)


def norm_name(s):
    return re.sub(r"\(.*?\)|\s", "", str(s or ""))


def load_targets():
    """제출내역 엑셀들(.xls → 임시 .xlsx) → [(사업자번호, 성명/상호, 작년 제출 여부)] — 앞 파일(작년)이 먼저."""
    tmp = tempfile.mkdtemp()
    jobs = [(s, os.path.join(tmp, f"src{i}.xlsx"), 51) for i, s in enumerate(SRC) if os.path.exists(s)]
    cm.excel_batch(jobs)
    out = {}
    for k, (_, dst, _) in enumerate(jobs):
        for ws in openpyxl.load_workbook(dst, data_only=True, read_only=True).worksheets:
            for r in ws.iter_rows(values_only=True):
                biz = re.sub(r"\D", "", str(r[5] if len(r) > 6 else ""))
                if len(biz) == 10 and str(r[1] or "").startswith("사업장현황") and biz not in out:
                    out[biz] = (biz, str(r[6] or "").strip(), k == 0)
    return [t for t in out.values() if not any(x in t[1] for x in EXCLUDE)]


def folders(name, base):
    """이름 앞 글자(괄호 뗀 성명)로 시작하는 폴더들의 파일 이름."""
    key = norm_name(name)[:3]
    if not key or not os.path.isdir(base):
        return {}
    return {d: sorted(os.listdir(os.path.join(base, d))) for d in os.listdir(base)
            if os.path.isdir(os.path.join(base, d)) and norm_name(d).startswith(key)}


# ── 읽기 ─────────────────────────────────────────────
def data_path(biz):
    return os.path.join(DATA, f"{biz}.json")


def reuse_book(biz):
    """장부 점검(book_check)이 오늘 읽은 같은 사업자번호 자료."""
    for f in glob.glob(os.path.join(BOOK, "*.json")):
        try:
            d = json.load(open(f, encoding="utf-8"))
        except Exception:
            continue
        if d.get("biz") == biz and str(d.get("read", "")).startswith(f"{datetime.date.today():%Y-%m-%d}"):
            return d
    return None


def do_read(targets, redo):
    from playwright.sync_api import sync_playwright
    import wehago_book_check_axtax as BC
    os.makedirs(DATA, exist_ok=True)
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        main = cm.wehago_main(ctx)
        for k, (biz, name, _) in enumerate(targets, 1):
            f = data_path(biz)
            old = json.load(open(f, encoding="utf-8")) if os.path.exists(f) else {}
            if not redo and str(old.get("read", "")).startswith(f"{datetime.date.today():%Y-%m-%d}") and old.get("none", "위하고 회계 회사 없음") == "위하고 회계 회사 없음":   # 실패(시간 초과 등)는 다시 읽음
                print(f"[{k}] 오늘 자료 있음 — 건너뜀"); continue
            d = None if redo else reuse_book(biz)
            how = "장부점검 자료 재사용" if d else ""
            if not d:
                try:
                    try:
                        d = BC.read_firm(ctx, main, 900 + k, name, biz)
                        how = "위하고 읽음"
                    except Exception as e:
                        if "Timeout" not in str(e):
                            raise
                        # 일반전표 '기간'·시산표 '조회'가 안 눌리는 곳(전표가 아예 없는 2곳, 2026-12-22) — 매입매출장만 읽음
                        d = read_sales_only(ctx, main, biz, name, BC)
                        d["note"] = "일반전표·시산표 못 읽음(전표 없음으로 짐작) — 매입매출장만"
                        how = "위하고 읽음(일반전표 빼고)"
                except SystemExit:
                    raise
                except BC.Many as e:
                    d = {"biz": biz, "none": f"같은 번호 회계 회사 {e} 곳 — 사람이 고름"}; how = "확인필요"
                except Exception as e:
                    msg = str(e).splitlines()[0][:80]
                    d = {"biz": biz, "none": "위하고 회계 회사 없음" if "버튼 0개" in msg else msg}
                    how = d["none"]
                d["read"] = f"{datetime.datetime.now():%Y-%m-%d %H:%M}"
            json.dump(d, open(f, "w", encoding="utf-8"), ensure_ascii=False)
            print(f"[{k}] {how}", flush=True)
            cm.rest(2, 4)


def read_sales_only(ctx, main, biz, name, BC):
    """book_check.read_firm ① 매입매출장 부분만(같은 방법: 메뉴 a#menu_3 → SABK0116 → 조회 응답 tab_search)."""
    with BC.open_sa(ctx, main, biz, name) as sa:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click(); sa.wait_for_timeout(500)
        sa.locator("a#menu_3").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SABK0116.text_link").first.click(); sa.wait_for_timeout(6000)
        with sa.expect_response(lambda r: "/smarta/sabk0116/tab_search" in r.url, timeout=90000) as ri:
            sa.locator("button:visible:has-text('조회')").first.click()
        return {"biz": biz, "sales": ri.value.json()["result"], "tb": {}, "gl": []}


# ── 정리 ─────────────────────────────────────────────
def rows_of(d):
    s = d.get("sales") or []
    return [r for r in s if r.get("ty_mth2")]   # ty_mth2 없는 줄 = 월계·누계


def summarize(d):
    """자료 하나 → 수입금액 구성·월별·매입·확인할 줄·빠진 것. 금액은 공급가액(mn_mnam)+세액(mn_vat) = 합계(mn_sum) 기준."""
    rows = rows_of(d)
    sales = [r for r in rows if r.get("ty_mth") == 1]
    buys = [r for r in rows if r.get("ty_mth") == 2]
    comp = collections.OrderedDict()
    for r in sales:
        k = SALE_COL.get(r["ty_mth2"], r.get("nm_mth2") or str(r["ty_mth2"]))
        c = comp.setdefault(k, [0, 0, 0]); c[0] += 1; c[1] += cm.num(r.get("mn_mnam")); c[2] += cm.num(r.get("mn_sum"))
    month = {m: 0 for m in range(1, 13)}
    for r in sales:
        m = int(str(r.get("da_date"))[4:6]); month[m] += cm.num(r.get("mn_sum"))
    buy = collections.OrderedDict()
    for r in buys:
        k = BUY_COL.get(r["ty_mth2"], r.get("nm_mth2") or str(r["ty_mth2"]))
        c = buy.setdefault(k, [0, 0, 0]); c[0] += 1; c[1] += cm.num(r.get("mn_mnam")); c[2] += cm.num(r.get("mn_sum"))
    check = [r for r in buys if cm.num(r.get("mn_sum")) >= BIG or not (r.get("nm_trade") or "").strip()]
    tb = (d.get("tb") or {}).get("main_rows") or []
    income = [(r.get("cd_acctit"), (r.get("nm_name") or r.get("nm_acctitpr") or "").strip(), cm.num(r.get("rrp")))
              for r in tb if str(r.get("cd_acctit") or "").startswith("4") and cm.num(r.get("rrp"))]
    last = max((str(r.get("da_date")) for r in sales), default="")
    now_m = datetime.date.today().month if datetime.date.today().year == Y else 12
    miss = []
    empty = [m for m in range(1, now_m + 1) if not month[m]]
    if empty:
        miss.append(f"매출 없는 달: {', '.join(map(str, empty))}월")
    if sales and last[4:6] != "12":
        miss.append(f"마지막 매출 {last[:4]}-{last[4:6]}-{last[6:]} — 12월분 자료 받아 넣어야 함")
    if not buys:
        miss.append("매입 0건 — 계산서·세금계산서·카드 매입 자료 확인")
    if not income and tb:
        miss.append("시산표 수익(4xx) 계정 0 — 수입금액 장부 반영 확인")
    return {"comp": comp, "month": month, "buy": buy, "check": check, "income": income, "miss": miss,
            "n_sales": len(sales), "n_buys": len(buys)}


def requests(name, kind, sm, last_files, this_files):
    """요청자료(금액 없음)."""
    out = []
    if kind == "의료":
        out += ["국민건강보험공단 요양급여·의료급여 지급내역(2026년 1~12월 진료분, 지급통보서)",
                "월별 진료비 수납 집계표(본인부담금·비급여 구분, 12월분 포함)",
                "비급여 진료 항목별 수입·인원(의료업자 수입금액 검토표용)",
                "카드사 매출 내역 12월분 / 현금영수증 발행 내역 12월분",
                "2026년 새로 산 의료장비·비품 계약서·세금계산서, 리스·대출 상환 스케줄",
                "사업장 임대차계약서 변경분(없으면 '변경 없음' 회신)", "기부금·경조사비 등 증빙(있으면)"]
    elif kind == "주택임대":
        got = [f for fs in this_files.values() for f in fs]
        has_contract = any(re.search(r"계약", f) for f in got)
        has_bank = any(re.search(r"거래내역|통장|\.xls", f) for f in got)
        out += [("2026년 임대차계약서 — 올해 폴더에 받은 계약서 있음(갱신·추가분만 다시 확인)" if has_contract
                 else "2026년 임대차계약서(갱신·변경·새 계약 — 변경 없으면 '변경 없음' 회신)"),
                ("임대료 입금 통장 내역 — 올해 폴더에 받은 내역 있음(1~12월 다 있는지 확인)" if has_bank
                 else "임대료 입금 통장 내역 2026년 1~12월"),
                "2026년 임대 주택 변동(새로 산 집·판 집·임대 끝난 집)", "보증금 변동 내역"]
    else:
        out += ["12월분 매출 자료(카드·현금영수증·계산서 발행분)", "2026년 계산서·세금계산서 수취분 중 위하고에 없는 것", "사업장 임대차계약서 변경분"]
    if sm:
        for m in sm["miss"]:
            if m.startswith("매출 없는 달"):
                out.append(m.replace("매출 없는 달", "이 달들 매출 자료(장부에 매출 없음)"))
    return out


def kind_of(name, d, dirs=()):
    if MEDICAL.search(name or ""):
        return "의료"
    if re.search(r"주택|임대", " ".join([name or "", *dirs])):   # 작년·올해 폴더 이름(예 '○○○ 주택')도 봄
        return "주택임대"
    if not (d and not d.get("none")):
        return "주택임대"   # 위하고 장부 없는 곳은 작년에 모두 주택임대 개인이었음(2026-12-22 폴더 확인) — 짐작, 시트에 [짐작] 표시
    return "기타"


def build(targets):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "요약"
    ws.append([f"{Y}귀속 사업장현황신고 준비 — 기한 {DUE} — 만든 날 {datetime.date.today()} (읽기만, 금액은 매입매출장 합계 기준)"])
    ws.append(["번호", "성명/상호", "사업자번호", "작년 제출", "구분", "위하고 장부", "매출 건수", "매출 합계", "매입 건수", "빠진 자료", "요청 수"])
    for c in ws[2]:
        c.font = B
    rq = wb.create_sheet("요청자료")
    rq.append([f"{Y}귀속 사업장현황신고 요청자료 (기한 {DUE} 전 회신 요청)"]); rq.append(["번호", "성명/상호", "요청할 자료"])
    for c in rq[2]:
        c.font = B
    stat = []
    for k, (biz, name, last) in enumerate(targets, 1):
        f = data_path(biz)
        d = json.load(open(f, encoding="utf-8")) if os.path.exists(f) else None
        has = bool(d and not d.get("none"))
        sm = summarize(d) if has else None
        lf, tf = folders(name, LAST_DIR), folders(name, THIS_DIR)
        kind = kind_of(name, d, list(lf) + list(tf))
        if sm and kind == "주택임대":   # 주택임대는 매입 없어도 신고 가능 — 빠진 자료에서 뺌[짐작]
            sm["miss"] = [m for m in sm["miss"] if not m.startswith("매입 0건")]
        if sm and d.get("note"):
            sm["miss"].append(d["note"])
        req = requests(name, kind, sm, lf, tf)
        ws.append([k, name, f"{biz[:3]}-{biz[3:5]}-{biz[5:]}", "O" if last else "재작년만", kind + ("" if has or kind != "주택임대" else " [짐작]"),
                   "있음" if has else (d or {}).get("none", "안 읽음(--read)"),
                   sm["n_sales"] if sm else None, sum(v[2] for v in sm["comp"].values()) if sm else None,
                   sm["n_buys"] if sm else None, " / ".join(sm["miss"]) if sm else "", len(req)])
        if sm and sm["miss"]:
            ws.cell(ws.max_row, 10).fill = YEL
        for t in req:
            rq.append([k, name, t])
        sh = wb.create_sheet(f"{k:02d}_{norm_name(name)[:20]}")
        sh.append([f"{name} ({biz[:3]}-{biz[3:5]}-{biz[5:]}) — {kind}"]); sh["A1"].font = B
        if not has:
            sh.append(["위하고 장부", (d or {}).get("none", "안 읽음")])
            sh.append(["작업할 내역", "임대차계약서로 월 임대료 × 임대 개월 = 수입금액(주택임대는 간주임대료 없음 — 사람이 확인), 작년 신고서와 비교"])
        else:
            sh.append(["가. 수입금액 구성 (매입매출장 매출)", "건수", "공급가액", "합계"])
            for kk, v in sm["comp"].items():
                sh.append([kk] + v)
            sh.append(["수익 계정(시산표 대변 잔액)", "계정코드", "", "금액"])
            for code, nm, v in sm["income"]:
                sh.append([nm, code, None, v])
            sh.append([]); sh.append(["나. 월별 매출 합계"] + [f"{m}월" for m in range(1, 13)])
            sh.append([""] + [sm["month"][m] for m in range(1, 13)])
            for m in range(1, 13):
                if not sm["month"][m]:
                    sh.cell(sh.max_row, m + 1).fill = YEL
            sh.append([]); sh.append(["다. 매입 (사업장현황 매입 칸)", "건수", "공급가액", "합계"])
            for kk, v in sm["buy"].items():
                sh.append([kk] + v)
            sh.append([]); sh.append([f"확인할 매입 줄 (합계 {BIG:,}원 이상 또는 거래처 빈칸 — 자산·개인 사용·불공제 확인 [짐작 기준])", "일자", "유형", "거래처", "품명", "공급가액", "합계", "계정"])
            for r in sorted(sm["check"], key=lambda r: -cm.num(r.get("mn_sum")))[:60]:
                sh.append(["", r.get("da_date"), r.get("nm_mth2"), r.get("nm_trade"), r.get("nm_good"), cm.num(r.get("mn_mnam")), cm.num(r.get("mn_sum")), r.get("nm_acctit")])
            sh.append([]); sh.append(["라. 빠진 자료"] + (sm["miss"] or ["없음"]))
        sh.append([]); sh.append(["작년 폴더 파일(참고)"])
        for dname, fs in lf.items():
            sh.append([dname, ", ".join(fs[:15]) + (" …" if len(fs) > 15 else "")])
        sh.append(["올해 폴더 받은 파일"])
        for dname, fs in tf.items():
            sh.append([dname, ", ".join(fs[:15]) + (" …" if len(fs) > 15 else "")])
        sh.column_dimensions["A"].width = 46
        for col in "BCDEFGH":
            sh.column_dimensions[col].width = 16
        stat.append((k, has, len(req), sm))
    for col, w in zip("ABCDEFGHIJK", (5, 22, 14, 9, 12, 22, 9, 14, 9, 60, 7)):
        ws.column_dimensions[col].width = w
    rq.column_dimensions["B"].width = 22; rq.column_dimensions["C"].width = 90
    for ws_ in (ws, rq):
        for row in ws_.iter_rows():
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    path = os.path.join(cm.DESKTOP, f"사업장현황_{Y}귀속_준비_{datetime.date.today():%Y%m%d}.xlsx")
    wb.save(path)
    return path, stat


def recheck(path, targets, stat):
    """저장본 다시 열기: 회사 수·요청 줄 수·요청자료 시트에 숫자(금액) 없음·회사 시트 매출 합계 = 요약."""
    wb = openpyxl.load_workbook(path, read_only=True)
    bad = []
    if wb["요약"].max_row - 2 != len(targets):
        bad.append("요약 회사 수")
    rq = list(wb["요청자료"].iter_rows(min_row=3, values_only=True))
    if len(rq) != sum(s[2] for s in stat):
        bad.append("요청 줄 수")
    if any(re.search(r"\d{1,3}(,\d{3})+|\d{5,}", str(r[2] or "")) for r in rq):
        bad.append("요청자료에 금액 같은 숫자")
    for (k, has, _, sm), r in zip(stat, wb["요약"].iter_rows(min_row=3, values_only=True)):
        if has and r[7] != sum(v[2] for v in sm["comp"].values()):
            bad.append(f"{k}번 매출 합계")
    wb.close()
    return bad


def selftest():
    d = {"sales": [{"ty_mth": 1, "ty_mth2": 18, "da_date": "20260105", "mn_mnam": 100, "mn_sum": 100},
                   {"ty_mth": 1, "ty_mth2": 23, "da_date": "20260310", "mn_mnam": 50, "mn_sum": 50},
                   {"ty_mth": 1, "ty_mth2": None, "da_date": "", "mn_sum": 999},
                   {"ty_mth": 2, "ty_mth2": 53, "da_date": "20260201", "mn_mnam": 2_000_000, "mn_sum": 2_000_000, "nm_trade": "가"}],
         "tb": {"main_rows": [{"cd_acctit": "41300", "nm_name": "의료수입", "rrp": 150}]}}
    sm = summarize(d)
    assert sm["comp"]["신용카드"] == [1, 100, 100] and sm["comp"]["현금영수증"] == [1, 50, 50], sm["comp"]
    assert sm["month"][1] == 100 and sm["month"][2] == 0 and len(sm["check"]) == 1 and sm["buy"]["계산서 수취"][0] == 1
    assert any(m.startswith("매출 없는 달: 2") for m in sm["miss"]), sm["miss"]
    assert kind_of("아이러브안과의원", d) == "의료" and kind_of("홍길동", None) == "주택임대"
    r = requests("x", "주택임대", None, {}, {"홍 주택": ["홍 임대차계약서.jpg"]})
    assert r[0].startswith("2026년 임대차계약서 — 올해 폴더에 받은") and not any(re.search(r"\d{5,}", t) for t in r)
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--read", action="store_true")
    ap.add_argument("--redo", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    t = cm.Laps()
    targets = load_targets()
    print(f"대상 {len(targets)}곳 (제출내역 엑셀 {len([s for s in SRC if os.path.exists(s)])}개)")
    t.lap("대상")
    if a.read:
        do_read(targets, a.redo); t.lap("위하고 읽기")
    path, stat = build(targets); t.lap("엑셀")
    bad = recheck(path, targets, stat)
    print(f"장부 있음 {sum(1 for s in stat if s[1])}곳 · 요청 {sum(s[2] for s in stat)}줄")
    print("재검사 " + ("같음" if not bad else "★다름: " + ", ".join(bad)))
    print("저장:", path)
    print(t)


if __name__ == "__main__":
    main()
