# -*- coding: utf-8 -*-
"""위하고 SmartA 자동전표 — 지정 기간(기본 1~6월) 안의 미처리 줄 목록 → 바탕화면 엑셀 (조회만, 화면지도 섹션 37).
명령: "자료 수집하기 1월~6월 … 신고후 발생된 내역 엑셀로" (사용자 2026-12-08)
  = 1~6월 수집 뒤, 거래일 1~6월인데 아직 전표 안 된(전표확정·삭제·제외 아닌) 줄 = 1기 신고 뒤 생긴 것으로 본다(사용자 정의).
명단 = 김은정 부가세신고 거래처.xlsx 전부(한미식품은 명단에 없음, 사용자 확인 2026-12-08).
사용:  python -I wehago_unsent_period_axtax.py                 1~6월, 명단 전체
       python -I wehago_unsent_period_axtax.py --rows 3 --keys  3번만 + 그리드 열 이름 출력(값 없음)
       python -I wehago_unsent_period_axtax.py --selftest
아무것도 고치지 않는다: 카드 화면 열기 → 시작일·구분·전표상태 맞추기 → 조회 → 읽기. 위하고 Esc 키는 쓰지 않는다.
"""
import os, sys, re, time, random, argparse, datetime
import openpyxl
from openpyxl.styles import PatternFill, Font

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # python -I 는 스크립트 폴더를 경로에 안 넣음
import wehago_autoslip_send_axtax as A

LIST = A.LIST
DONE = {"전표확정", "확정", "삭제", "제외", "확정제외", ""}  # 처리 끝난 상태(글씨). ""=통장 전일잔액 줄
OUT = r"C:\Users\admin\Desktop\자동전표_{a}~{b}월_미처리_{d}.xlsx"

# 줄 읽기(값은 파일로만): 상태 글씨·일자·거래처·합계. 통장은 입금/출금.
ROWS_JS = """(keys)=>{const g=Grids.getActiveGrid(); if(!g) return null; const out=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i), d=g.getDisplayValues?g.getDisplayValues(i):{};
    const da=String(v.da_sbook||v.da_wrt||v.da_issue||v.dt_wrt||'').replace(/\\D/g,'').slice(0,8);
    out.push({st:String(d.ty_jungstat!=null?d.ty_jungstat:v.ty_jungstat).trim(), da, nm:String(v.nm_trade||'').trim(),
      total:Number(v.mn_total||v.mn_sum||v.mn_hap||0), dep:Number(v.deposit_amount||0), wd:Number(v.withdraw_amount||0),
      good:String(v.nm_good||v.nm_remark||'').trim()})}
  return {rows:out, keys: keys && g.getItemCount() ? Object.keys(g.getValues(0)) : []}}"""


def in_period(da, a, b):
    return len(da) == 8 and da[:4] == str(datetime.date.today().year) and a <= int(da[4:6]) <= b


def pick(rows, a, b):
    """미처리 + 기간 안 줄만. 일자 없는 미처리 줄이 있으면 읽기가 틀린 것 → Fail."""
    if any(r["st"] not in DONE and len(r["da"]) != 8 for r in rows):
        raise A.Fail("일자 칸을 못 읽음 — 멈춤")
    return [r for r in rows if r["st"] not in DONE and in_period(r["da"], a, b)]


def end_ok(sc, b):
    """기간 칸 끝 날짜가 b월 말 이후인지 (화면이 지난 조건을 기억함)."""
    d = re.findall(r"(\d{4})\.(\d{2})\.(\d{2})", " ".join(sc.locator("div.period_wrap:visible").all_inner_texts()))  # 시작·끝이 서로 다른 period_wrap
    if len(d) < 2:
        raise A.Fail("기간 칸 글을 못 읽음")
    if int(d[-1][1]) < b and int(d[-1][0]) <= datetime.date.today().year:
        raise A.Fail(f"조회 끝 날짜가 {b}월 전 — 멈춤")


def fiscal_start(sa, a, b):
    """위쪽 회계기간 버튼 → 시작 MMDD (기간 시작월보다 늦으면 회계기간 시작일). 겹치지 않으면 Fail (collect run_one 과 같은 읽기)."""
    fy = [re.findall(r"\d{4}\.\d{2}\.\d{2}", t) for t in sa.locator("button:visible").all_inner_texts()]
    fy = [x for x in fy if len(x) == 2]
    if len(fy) != 1:
        raise A.Fail(f"회계기간 버튼 {len(fy)}개")
    return pick_start(*fy[0], a, b)


def pick_start(fs, fe, a, b):
    y = datetime.date.today().year
    lo, hi = datetime.date(y, a, 1), datetime.date(y, b, 28)
    s, e = (datetime.datetime.strptime(x, "%Y.%m.%d").date() for x in (fs, fe))
    if s > hi or e < lo:
        raise A.Fail(f"회계기간 {s}~{e} 가 {a}~{b}월과 겹치지 않음")
    return max(s, lo).strftime("%m%d")


def open_card(ctx, sa, item, side):
    cards = sa.locator("a.data_svc_card")
    hit = [k for k, t in enumerate(cards.all_inner_texts()) if A.parse_card(t)[:2] == (item, side)]
    if len(hit) != 1:
        raise A.Fail(f"{item}{side} 카드 {len(hit)}개")
    with ctx.expect_page(timeout=20000) as np:
        cards.nth(hit[0]).click()
    sc = np.value
    sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
    if A.is_login(sc):
        sc.close(); raise SystemExit("로그인 화면 — 중단")
    return sc


def read_item(ctx, sa, item, side, a, b, keys, start=None):
    sc = open_card(ctx, sa, item, side)
    try:
        start = start or f"{a:02d}01"
        if item == "통장":
            bad = sc.locator(".WSC_LUXDraggableDialog:visible").filter(has_text="통장 이상 데이터 확인")
            if bad.count():  # 지난해 안내 창: '확인'만(삭제 금지), 올해 자료면 멈춤 — autoslip send_bank 과 같게
                if str(datetime.date.today().year) in bad.first.inner_text():
                    raise A.Fail("'통장 이상 데이터 확인' 창에 올해 자료 — 멈춤")
                bad.first.locator("button", has_text=re.compile(r"^\s*확인\s*$")).click(); sc.wait_for_timeout(1500)
            A.set_start(sc, start); end_ok(sc, b)
            sel = sc.locator("select:visible")
            if sel.count() != 1:
                raise A.Fail(f"계좌 선택칸 {sel.count()}개")
            out, oi, n_acc = [], 0, 1
            while oi < n_acc:
                with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                    if oi:
                        sel.first.select_option(index=oi)
                    else:
                        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
                sc.wait_for_timeout(2000)
                if not oi:
                    n_acc = sel.first.locator("option").count()
                A.bank_filter(sc, "전체")
                got = sc.evaluate(ROWS_JS, keys)
                if got is None:
                    raise A.Fail("그리드를 못 잡음")
                if keys:
                    print("  통장 열:", got["keys"])
                out += [dict(r, acc=oi + 1) for r in pick(got["rows"], a, b)]
                oi += 1
            return out
        if item in A.CARDCASH:
            A.cc_prepare(sc, side, start)  # 구분·시작일·전표상태(전표확정 포함) 맞추고 조회
            end_ok(sc, b)
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        else:
            A.set_start(sc, start); end_ok(sc, b)
            if A.query(sc, A.SIMPLE[item]) is None:
                raise A.Fail("그리드를 못 잡음")
        got = sc.evaluate(ROWS_JS, keys)
        if got is None:
            raise A.Fail("그리드를 못 잡음")
        if keys:
            print(f"  {item}{side} 열:", got["keys"])
        return pick(got["rows"], a, b)
    finally:
        if not sc.is_closed():
            sc.close()


def save(path, data, summary):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "회사별"
    ws.append(["번호", "구분", "상호", "미처리 줄", "비고"])
    for r in summary:
        ws.append(list(r))
        if r[3]:
            ws.cell(ws.max_row, 4).fill = PatternFill("solid", fgColor="FFFF00")
    d = wb.create_sheet("줄 목록")
    d.append(["번호", "상호", "항목", "매출매입", "계좌", "일자", "거래처", "적요/품명", "합계", "입금", "출금", "전표상태"])
    for idx, name, item, side, r in data:
        da = r["da"]
        d.append([idx, name, item, side, r.get("acc", ""), f"{da[:4]}-{da[4:6]}-{da[6:]}", r["nm"], r["good"],
                  r["total"] or None, r["dep"] or None, r["wd"] or None, r["st"]])
    for c in d[1] + ws[1]:
        c.font = Font(bold=True)
    for col in "IJK":
        for c in d[col][1:]:
            c.number_format = "#,##0"
    wb.save(path)


def recheck(path, data, summary):
    """저장본을 다시 열어 줄 수·합계를 메모리 값과 맞춘다."""
    wb = openpyxl.load_workbook(path, read_only=True)
    rows = list(wb["줄 목록"].iter_rows(min_row=2, values_only=True))
    s = list(wb["회사별"].iter_rows(min_row=2, values_only=True))
    assert len(rows) == len(data), f"줄 수 {len(rows)} ≠ {len(data)}"
    assert sum(r[8] or 0 for r in rows) == sum(x[4]["total"] for x in data), "합계 다름"
    assert sum(r[3] or 0 for r in s) == len(data) and len(s) == len(summary), "회사별 줄 수 다름"
    return len(rows)


def selftest():
    y = datetime.date.today().year
    rows = [{"st": "확정가능", "da": f"{y}0315"}, {"st": "전표확정", "da": f"{y}0315"}, {"st": "미추천", "da": f"{y}0701"},
            {"st": "", "da": ""}, {"st": "중복전표", "da": f"{y}0630"}, {"st": "가능", "da": f"{y - 1}0315"}]
    assert [r["da"] for r in pick(rows, 1, 6)] == [f"{y}0315", f"{y}0630"]
    try:
        pick([{"st": "가능", "da": ""}], 1, 6); raise AssertionError
    except A.Fail:
        pass
    import tempfile
    p = os.path.join(tempfile.mkdtemp(), "t.xlsx")
    data = [(1, "가", "통장", "", {"st": "가능", "da": f"{y}0102", "nm": "", "good": "", "total": 0, "dep": 5, "wd": 0, "acc": 1}),
            (1, "가", "현금영수증", "매입", {"st": "미추천", "da": f"{y}0203", "nm": "x", "good": "", "total": 1100, "dep": 0, "wd": 0})]
    save(p, data, [(1, "개인", "가", 2, ""), (2, "법인", "나", 0, "자료 없음")])
    assert recheck(p, data, [1, 2]) == 2
    assert pick_start(f"{y}.01.02", f"{y}.12.31", 1, 6) == "0102" and pick_start(f"{y}.01.01", f"{y}.12.31", 1, 6) == "0101"
    try:
        pick_start(f"{y}.08.11", f"{y}.12.31", 1, 6); raise AssertionError
    except A.Fail:
        pass
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="a", type=int, default=1, help="시작 월")
    ap.add_argument("--to", dest="b", type=int, default=6, help="끝 월")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--keys", action="store_true", help="그리드 열 이름 출력(조사용)")
    ap.add_argument("--selftest", action="store_true")
    o = ap.parse_args()
    if o.selftest:
        return selftest()
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).worksheets[0]
    targets = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        biz = re.sub(r"\D", "", str(r[3] or ""))
        if len(biz) == 10 and (not o.rows or i in o.rows):
            targets.append((i, str(r[1] or "").strip(), str(r[2] or "").strip(), biz))
    path = OUT.format(a=o.a, b=o.b, d=f"{datetime.date.today():%Y%m%d}")
    if o.rows:  # 일부만 다시 돌릴 때 전체 결과 파일을 덮지 않게
        path = path.replace(".xlsx", "_일부.xlsx")
    print(f"대상 {len(targets)}곳 / {o.a}~{o.b}월 미처리 / 결과 {path}")
    from playwright.sync_api import sync_playwright
    data, summary = [], []
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(A.CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        for k, (idx, kind, name, biz) in enumerate(targets):
            if k:
                time.sleep(random.uniform(2, 5))
            sa, n, notes = None, 0, []
            try:
                sa = A.open_smarta(ctx, mains[0], biz, name, idx)
                notice = sa.locator(".WSC_LUXDialog:visible button.close_btn", has_text="닫기")
                if notice.count():
                    notice.first.click(); sa.wait_for_timeout(1000)
                start = fiscal_start(sa, o.a, o.b)
                for c in A.survey(sa):
                    if c[4] <= 0 or (c[0] != "통장" and not c[1]):
                        continue
                    try:
                        got = read_item(ctx, sa, c[0], c[1], o.a, o.b, o.keys, start)
                    except A.Fail as e:
                        notes.append(f"{c[0]}{c[1]} 멈춤: {e}"); continue
                    data += [(idx, name, c[0], c[1], r) for r in got]
                    n += len(got)
                    if got:
                        notes.append(f"{c[0]}{c[1]} {len(got)}줄")
            except SystemExit:
                raise
            except A.Fail as e:
                notes.append(f"건너뜀: {e}")
            except Exception as e:
                notes.append(f"오류: {str(e).splitlines()[0][:120]}")
            finally:
                if sa and not sa.is_closed():
                    sa.close()
            summary.append((idx, kind, name, n, " / ".join(notes) or "미처리 없음"))
            print(f"[명단 {idx}번] {n}줄 " + " / ".join(x for x in notes if "멈춤" in x or "건너뜀" in x or "오류" in x), flush=True)
    try:
        save(path, data, summary)
    except PermissionError:
        path = path.replace(".xlsx", f"_{datetime.datetime.now():%H%M}.xlsx"); save(path, data, summary)
    print(f"저장 {path} — 재검사 {recheck(path, data, summary)}줄 일치, 미처리 있는 회사 {sum(1 for s in summary if s[3])}곳, "
          f"멈춤·오류 회사 {sum(1 for s in summary if re.search('멈춤|건너뜀|오류', s[4]))}곳")


if __name__ == "__main__":
    main()
