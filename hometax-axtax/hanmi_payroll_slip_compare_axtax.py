"""한미식품 [원천] 급여대장(급여자료입력) ↔ [엣지] 일반전표 급여 반영 비교 — ★읽기만 (2026-12-12).

사용자: "원천의 급여대장이 엣지에 급여로 제대로 반영되었는지 비교" — 엣지는 일반전표에 반영한 급여와 비교.
  python -I hanmi_payroll_slip_compare_axtax.py                 # 2026년 귀속 1~11월
  python -I hanmi_payroll_slip_compare_axtax.py --months 11     # 한 달만
  python -I hanmi_payroll_slip_compare_axtax.py --reuse         # 오늘 읽은 json 재사용(화면 안 열고 비교만)
  python -I hanmi_payroll_slip_compare_axtax.py --selftest
원천: 위하고 검색 '한미식품' → 카드 중 '원천신고' 하나(wehago_paystmt_sheet open_screen) → SWSA0101 귀속월 지급일마다 조회 응답
      data_3(지급항목 am_tax) · data_4(공제 am_deductpay). 지급일마다 탭 새로 엶(구분 걸림 — 화면지도 17).
엣지: 검색 줄 글씨가 '[엣지]'로 시작하는 회계 → 전체메뉴 '일반전표입력' → 기간 0101~오늘 조회(research_salary show_period).
비교 열쇠 = 지급일(원천 dt_pay) = 엣지 전표일자. 그 날 급여 계정(SAL) 차변 합 ↔ 총지급, 예수금 대변 ↔ 공제 합(참고).
결과: 바탕화면\한미식품_급여반영비교_YYYYMMDD.xlsx, 저장 뒤 다시 열어 대조. 금액은 채팅에 안 적음(자릿수만).
"""
import os, sys, re, json, time, argparse, datetime, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from axtax_common import CDP, DESKTOP, Fail, wehago_main, rest, Laps

TODAY = datetime.date.today()
SAL = re.compile(r"^(임원급여|직원급여|급여|임금|상여금|제수당)$")   # 원천 급여대장에 대응하는 엣지 차변 계정 (2026-12-12 엣지 1~10월 전표로 확인)
JAP = re.compile(r"^잡급$")   # 일용직으로 짐작 — 급여대장(SWSA0101)에 없을 수 있어 따로 칸
# 엣지는 급여를 지급일이 아니라 '귀속월 말일'에 미지급으로 잡는다(1/31·2/28…, 추석 상여 9/22 예외) → 비교 열쇠 = 귀속월
WITH = re.compile(r"예수금")
RND = re.compile(r"^경상연구개발비$")   # 엣지는 품질팀 급여를 경상연구개발비로 잡음(적요 '급여' 든 줄만, 2026-12-12 1·10월 전표 확인)
RND_REMARK = re.compile(r"급여|임금|상여")
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "한미식품_급여반영")


# ── 원천: 급여자료입력 ─────────────────────────────
def read_won(c, main, y, rm):
    """귀속 rm월 지급일마다 {dt_pay, 인원, 지급{항목:금액}, 공제{항목:금액}}. 지급일마다 탭 새로(목록이 구분으로 걸러짐)."""
    import wehago_paystmt_sheet_axtax as ps
    out, todo, sig, i_done = [], None, None, 0
    while True:
        sa, why = ps.open_screen(c, main, "한미식품", "한미식품")   # 여럿이면 '원천신고' 카드 하나
        if not sa:
            raise Fail(f"원천 회사 못 고름: {why}")
        try:
            d, days = ps.paydays(sa, y, rm)
            if d is None:
                raise Fail(f"귀속 {rm}월: {days}")
            if todo is None:
                todo = [i for i, x in enumerate(days) if int(x.get("num") or 0) > 0]
                sig = [str(x["dt_pay"]) for x in days]
            elif [str(x["dt_pay"]) for x in days] != sig:
                raise Fail(f"귀속 {rm}월 지급일 목록이 다시 열 때 달라짐")
            if i_done >= len(todo):
                d.locator("button.WSC_LUXButton").first.click(); sa.wait_for_timeout(800)  # X (Esc 금지)
                return out
            i = todo[i_done]; day = days[i]
            dpr = sa.evaluate("devicePixelRatio")
            box = d.locator("canvas").first.bounding_box()
            sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (i + 0.5)) / dpr); sa.wait_for_timeout(500)
            d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
            with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
                sa.get_by_role("button", name="조회", exact=True).click()
            sa.wait_for_timeout(1500)
            j = rr.value.json()
            dp = str(day["dt_pay"]).replace("-", "")[:8]
            if {str(x.get("dt_pay")).replace("-", "")[:8] for x in j.get("data_1", [])} != {dp}:
                raise Fail(f"귀속 {rm}월 지급일 {i+1}번째 고르기 실패")
            name = lambda x: next((str(x[k]).strip() for k in x if k.startswith("nm_") and x[k]), "?")
            pay, ded = collections.Counter(), collections.Counter()
            for x in j.get("data_3", []):
                pay[name(x)] += round(float(x.get("am_tax") or 0))
            for x in j.get("data_4", []):
                ded[str(x.get("nm_deduct") or "?").strip()] += round(float(x.get("am_deductpay") or 0))
            out.append({"귀속": f"{y}-{rm:02d}", "dt_pay": dp, "인원": int(day.get("num") or 0), "지급": dict(pay), "공제": dict(ded)})
            i_done += 1
        finally:
            sa.close()
        time.sleep(2)


# ── 엣지: 일반전표 ─────────────────────────────
def read_edge(c, main, a_md, b_md):
    from wehago_autoslip_status_compare_axtax import pick
    import wehago_research_salary_axtax as w
    sa = pick(c, main, "한미식품", "[엣지]")
    try:
        sa.get_by_text("일반전표입력", exact=True).first.click(); sa.wait_for_timeout(6000)
        if "SABK0102" not in sa.url:
            raise Fail("엣지 일반전표입력으로 못 옮김")
        return w.show_period(sa, a_md, b_md)
    finally:
        sa.close()


def amt(r):
    return int(float(r.get("mn_bungae1") or 0)) + int(float(r.get("mn_bungae2") or 0))


def debit(r):  # 1 출금·3 차변
    return str(r.get("ty_gubn")) in ("1", "3")


def acct(l):
    return str(l.get("nm_acctit") or "").strip()


def edge_month(rows, ym):
    """엣지 ym(YYYYMM) 전표일 줄 중 급여 계정 차변 → (계정별 합, 잡급 합, 급여 줄이 있는 전표번호들, 예수금 대변 합)."""
    by, jap, nos, wit = collections.Counter(), 0, set(), 0
    slips = collections.defaultdict(list)
    for r in rows:
        if str(r.get("da_date"))[:6] == ym:
            slips[r.get("no_acct")].append(r)
    sal = lambda l: debit(l) and (SAL.search(acct(l)) or (RND.search(acct(l)) and RND_REMARK.search(str(l.get("nm_remark") or ""))))
    for n, ls in slips.items():   # ★한 전표번호에 그날 다른 거래도 섞여 있음 → 줄 단위로 고른다
        if not any((sal(l) or JAP.search(acct(l))) and debit(l) for l in ls):
            continue
        nos.add(n)
        for l in ls:
            if sal(l):
                by[acct(l)] += amt(l)
            elif JAP.search(acct(l)) and debit(l):
                jap += amt(l)
            elif WITH.search(acct(l)) and not debit(l) and "예수" in str(l.get("nm_remark") or ""):
                wit += amt(l)
    return dict(by), jap, sorted(nos, key=lambda x: int(x or 0)), wit


def compare(won, rows):
    months = collections.OrderedDict()
    for p in won:
        months.setdefault(p["귀속"], []).append(p)
    res = []
    for g, ps in months.items():
        tot = sum(sum(p["지급"].values()) for p in ps); ded = sum(sum(p["공제"].values()) for p in ps)
        by, jap, nos, wit = edge_month(rows, g.replace("-", ""))
        es = sum(by.values()); d = es - tot
        if not nos:
            st = "누락 — 엣지 그 달에 급여 전표 없음"
        elif d == 0:
            st = "같음"
        elif d + jap == 0 or es + jap == tot:
            st = "같음(잡급 포함하면)"
        else:
            st = f"금액 다름 (엣지−원천 {d:+,}" + (f", 잡급 넣으면 {d + jap:+,}" if jap else "") + ")"
        res.append([g, ", ".join(p["dt_pay"] for p in ps), max(p["인원"] for p in ps), tot, es, d, jap, ded, wit,
                    ", ".join(str(n) for n in nos), " / ".join(f"{k} {v:,}" for k, v in by.items()), st])
    return res, []


HEAD = ["귀속", "원천 지급일", "인원(최대)", "원천 총지급", "엣지 급여차변", "차이(엣지−원천)", "엣지 잡급(따로)", "원천 공제합", "엣지 예수금대변(회사부담 포함일 수)", "엣지 전표번호", "엣지 계정별", "판정"]


def write(res, extra, won, path):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import PatternFill, Font
    wb = Workbook(); ws = wb.active; ws.title = "비교"
    ws.append(HEAD)
    for r in res + extra:
        ws.append(r)
        if r[-1] != "같음":
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor="FFF2CC")
        for c in ws[ws.max_row][3:9]:
            c.number_format = "#,##0"
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJKL", [9, 20, 8, 14, 14, 12, 12, 14, 16, 14, 50, 50]):
        ws.column_dimensions[col].width = w
    w2 = wb.create_sheet("원천 항목별")
    w2.append(["귀속", "지급일", "구분", "항목", "금액"])
    for p in won:
        for k, v in p["지급"].items():
            w2.append([p["귀속"], p["dt_pay"], "지급", k, v])
        for k, v in p["공제"].items():
            w2.append([p["귀속"], p["dt_pay"], "공제", k, v])
    w3 = wb.create_sheet("설명")
    for t in ["원천 = 한미식품 [원천](원천신고 카드) 급여자료입력 SWSA0101, 귀속월·지급일마다 조회 응답 data_3 지급·data_4 공제.",
              "엣지 = 한미식품 [엣지] 일반전표입력, 귀속월에 전표일이 든 전표의 급여 계정(임원급여·직원급여·급여·임금·상여금·제수당 + 적요에 급여 든 경상연구개발비=품질팀) 차변 합. 엣지는 급여를 귀속월 말일 미지급으로 잡음.",
              "퇴직급여충당부채는 뺌. 잡급은 일용직으로 짐작해 따로 칸(급여대장에 없을 수 있음).",
              "판정은 원천 총지급(귀속월 지급일 전부 합) = 엣지 급여 차변 합. 예수금은 회사부담 4대보험이 같이 잡히면 공제합보다 클 수 있어 참고만.",
              "읽기만: 조회 외에 아무것도 누르지 않음."]:
        w3.append([t])
    w3.column_dimensions["A"].width = 120
    wb.save(path)
    back = [list(r) for r in load_workbook(path)["비교"].iter_rows(min_row=2, values_only=True)]
    nz = lambda rs: [[None if v == "" else v for v in r] for r in rs]
    if nz(back) != nz(res + extra):
        raise Fail("저장본이 계산값과 다름")


def selftest():
    L = lambda d, n, ac, g, a: {"da_date": d, "no_acct": n, "nm_acctit": ac, "ty_gubn": g, "mn_bungae1": a if g == "3" else 0, "mn_bungae2": a if g == "4" else 0}
    rows = [L("20261031", 1, "임금", "3", 800), L("20261031", 1, "직원급여", "3", 150), dict(L("20261031", 1, "경상연구개발비", "3", 50), nm_remark="10월 / 급여 / 품질팀"), L("20261031", 1, "경상연구개발비", "3", 7), dict(L("20261031", 1, "예수금", "4", 100), nm_remark="10월 / 근로소득세 예수"),
            L("20261031", 2, "퇴직급여충당부채", "3", 999), L("20260930", 7, "임금", "3", 500), L("20260930", 8, "잡급", "3", 30)]
    won = [{"귀속": "2026-10", "dt_pay": "20261110", "인원": 3, "지급": {"기본급": 800, "식대": 200}, "공제": {"소득세": 100}},
           {"귀속": "2026-09", "dt_pay": "20261010", "인원": 3, "지급": {"기본급": 530}, "공제": {}},
           {"귀속": "2026-08", "dt_pay": "20260910", "인원": 3, "지급": {"기본급": 1}, "공제": {}}]
    res, _ = compare(won, rows)
    assert res[0][-1] == "같음" and res[0][8] == 100 and res[0][9] == "1", res[0]
    assert res[1][-1] == "같음(잡급 포함하면)", res[1]
    assert res[2][-1].startswith("누락"), res[2]
    print("selftest ok")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--year", type=int, default=TODAY.year)
    ap.add_argument("--months", type=int, nargs="+", default=list(range(1, 12)))
    ap.add_argument("--reuse", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    os.makedirs(OUT, exist_ok=True)
    jw, je = os.path.join(OUT, f"원천_{TODAY:%Y%m%d}.json"), os.path.join(OUT, f"엣지일반전표_{TODAY:%Y%m%d}.json")
    t = Laps()
    if a.reuse and os.path.exists(jw) and os.path.exists(je):
        won, rows = json.load(open(jw, encoding="utf-8")), json.load(open(je, encoding="utf-8"))
    else:
        from playwright.sync_api import sync_playwright
        won = []
        with sync_playwright() as p:
            c = p.chromium.connect_over_cdp(CDP).contexts[0]
            main_pg = wehago_main(c)
            rows = read_edge(c, main_pg, "0101", f"{TODAY:%m%d}")
            print(f"엣지 일반전표 {len(rows)}줄"); t.lap("엣지")
            for m in a.months:
                rest()
                got = read_won(c, main_pg, a.year, m)
                print(f"원천 귀속 {m}월 지급일 {len(got)}개"); won += got
            t.lap("원천")
        json.dump(won, open(jw, "w", encoding="utf-8"), ensure_ascii=False)
        json.dump(rows, open(je, "w", encoding="utf-8"), ensure_ascii=False, default=str)
    res, extra = compare(won, rows)
    path = os.path.join(DESKTOP, f"한미식품_급여반영비교_{TODAY:%Y%m%d}.xlsx")
    try:
        write(res, extra, won, path)
    except PermissionError:
        path = path.replace(".xlsx", f"_{time.strftime('%H%M')}.xlsx"); write(res, extra, won, path)
    t.lap("엑셀")
    print("\n[요약] (금액은 파일에만)")
    for r in res:
        print(f"  귀속 {r[0]} 지급일 {r[1]} 인원 {r[2]}: {r[-1] if r[-1].startswith('같음') or r[-1].startswith('누락') else '금액 다름 (차이 자릿수 ' + str(len(str(abs(r[5])))) + ')'}")
    print(f"  판정: {dict(collections.Counter(r[-1].split(' ')[0] for r in res))}")
    print("저장:", path, "(저장본 다시 열어 대조 OK)")
    print(t)


if __name__ == "__main__":
    main()
