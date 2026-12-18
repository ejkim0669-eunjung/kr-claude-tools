"""자동전표 자료수집현황(SAAC0110) ↔ 전표전송현황(SAAC0108) 항목별 건수 비교 — ★읽기만 (2026-12-12).

화면을 열고 기간 시작일만 바꿔 '조회' 만 누른다. 전송·삭제·수집·일괄변경 버튼은 코드에 없다(사용자: 비교만, 전송·삭제 금지).
  python -I wehago_autoslip_status_compare_axtax.py                       # 기본: 한미식품 [엣지]·[원천], 0101~오늘
  python -I wehago_autoslip_status_compare_axtax.py --name 한미식품 --tags "[엣지]" "[원천]" --from 0101
  python -I wehago_autoslip_status_compare_axtax.py --selftest
회사 고르기: 위하고 메인 검색칸에 --name → 검색 줄 글씨가 태그로 '시작'하는 줄이 정확히 하나여야 함(아니면 멈춤).
결과: 바탕화면\자동전표_수집전송비교_YYYYMMDD.xlsx ('비교'·'수집일별'·'설명'), 저장 뒤 다시 열어 대조.
"""
import os, sys, re, time, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from axtax_common import CDP, DESKTOP, Fail, wehago_main, is_login, rest, Laps

# 자료수집현황 top_select 열 → 항목 (2026-12-12 엣지 12-12 줄을 화면과 맞춰 확인. dg031·dg051 은 그날 둘 다 빈칸이라 짐작)
DG = {"dg011": "전자세금계산서 매출", "dg012": "전자세금계산서 매입", "dg041": "전자계산서 매출", "dg042": "전자계산서 매입",
      "dg031": "신용카드 매출(짐작)", "dg023": "신용카드 매입", "dg021": "현금영수증 매출", "dg022": "현금영수증 매입", "dg051": "통장(짐작)"}
# 전표전송현황 saac0108 열 (화면 머리글과 맞춰 확인)
SEND = [("no_send", "미전송"), ("t2", "전표확정"), ("t6", "확정후삭제"), ("t3", "확정제외"), ("sum_total", "전체")]  # t3=확정제외·t6=확정후삭제 (엣지 매출 247=확정제외 화면 대조)


def item_of_title(title):
    """saac0108 title '매출_전자세금계산서' → DG 항목 이름 (없으면 None)."""
    side, _, kind = title.partition("_")
    if "통장" in title:
        return DG["dg051"]
    for v in DG.values():
        base = v.replace("(짐작)", "")
        if kind and base.startswith(kind) and side in base:
            return v
    return None


def cnt(v):
    if v in (None, "") or v == "실패":  # 자료수집현황 칸에 '실패'(그날 수집 실패) — 건수 0, 실패 날 수는 따로 셈
        return 0
    return int(float(str(v).replace(",", "")))


def judge(collect, row):
    if row is None:
        return "전표전송현황에 줄 없음"
    parts = cnt(row["no_send"]) + cnt(row["t2"]) + cnt(row["t3"]) + cnt(row["t6"])
    msg = []
    if parts != cnt(row["sum_total"]):
        msg.append(f"전송현황 칸 합({parts})≠전체")
    d = collect - cnt(row["sum_total"])
    if d > 0:
        msg.append(f"수집 {d}건 많음(같은 자료 재수집=중복 짐작)")
    elif d < 0:
        msg.append(f"전송현황 {-d}건 많음(수집 기록 밖 자료 또는 수집 누락 짐작)")
    if cnt(row["t6"]):
        msg.append(f"확정후삭제 {cnt(row['t6'])}건(전표에서 지워짐 — 누락 확인)")
    return " / ".join(msg) or "같음"


def pick(ctx, main, name, tag):
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(name); box.press("Enter"); main.wait_for_timeout(3000)
    btns = main.locator("button.btn_quick:visible", has_text="회계")
    hit = [i for i in range(btns.count()) if btns.nth(i).locator("xpath=ancestor::li[1]").inner_text().strip().startswith(tag)]
    if len(hit) != 1:
        raise Fail(f"{tag} 로 시작하는 줄 {len(hit)}개 — 하나가 아니라 멈춤")
    with ctx.expect_page(timeout=20000) as np:
        btns.nth(hit[0]).click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    if is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단")
    return sa


def query_menu(sa, menu, part, mmdd):
    """SmartA 전체메뉴 첫 화면에서 메뉴 글씨 클릭 → 시작일 MMDD → 조회 → 응답 JSON 의 data."""
    sa.get_by_text(menu, exact=True).first.click(); sa.wait_for_timeout(5000)
    dp = sa.locator(".WSC_LUXPeriodDatePicker:visible .WSC_LUXDatePicker").first.locator("span[tabindex]")
    dp.nth(1).click(); sa.wait_for_timeout(300)  # 월 칸부터 MMDD (연도 그대로) — 주소 메뉴ID 바꾸기는 999 Error
    sa.keyboard.type(mmdd, delay=80); sa.keyboard.press("Enter"); sa.wait_for_timeout(800)
    got = sa.locator(".WSC_LUXPeriodDatePicker:visible").first.inner_text().replace("\n", "")
    if f".{mmdd[:2]}.{mmdd[2:]}" not in got.split("~")[0]:
        raise Fail(f"{menu} 시작일 안 바뀜 ({got})")
    with sa.expect_response(lambda r: part in r.url, timeout=30000) as rr:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click()
    j = rr.value.json()
    sa.wait_for_timeout(1500)
    return (j.get("data") if isinstance(j, dict) else j) or [], got


def one(ctx, main, name, tag, mmdd):
    out = []
    for menu, part in [("자료수집현황", "collectingdata/top_select"), ("전표전송현황", "saac0108")]:
        sa = pick(ctx, main, name, tag)  # 화면마다 새로 연다 — 전체메뉴 첫 화면으로 되돌아가는 방법이 없음(hash 바꾸기 실패)
        try:
            out.append(query_menu(sa, menu, part, mmdd))
        finally:
            sa.close()
        rest()
    (top, p1), (send, p2) = out
    coll = {v: sum(cnt(r.get(k)) for r in top) for k, v in DG.items()}
    fails = {v: sum(r.get(k) == "실패" for r in top) for k, v in DG.items()}
    by_item = {}
    for r in send:
        it = item_of_title(r.get("title", ""))
        if it is None:
            print("  ! 모르는 전송현황 줄:", r.get("title"))
        else:
            by_item[it] = r
    rows = []
    for it in DG.values():
        r = by_item.get(it)
        if r is None and coll[it] == 0:
            continue  # 둘 다 없음
        rows.append([tag, it, coll[it]] + [cnt(r[k]) if r else None for k, _ in SEND]
                    + [(coll[it] - cnt(r["sum_total"])) if r else None,
                       judge(coll[it], r) + (f" / 수집 실패 {fails[it]}일" if fails[it] else ""),
                       (r or {}).get("dt_insert", ""), (r or {}).get("da_sbook", "")])
    daily = [[tag, r.get("da_scrpend")] + [r.get(k) if r.get(k) == "실패" else cnt(r.get(k)) for k in DG] for r in top]
    return rows, daily, p1, p2


HEAD = ["회사", "항목", "수집합(자료수집현황)"] + [n for _, n in SEND] + ["차이(수집−전체)", "판정", "최종수집일", "최종거래일"]


def write(rows, daily, periods, path):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import PatternFill, Font
    wb = Workbook(); ws = wb.active; ws.title = "비교"
    ws.append(HEAD)
    for r in rows:
        ws.append(r)
        if r[-3] != "같음":  # 판정 칸
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor="FFF2CC")
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJKL", [10, 22, 12, 8, 8, 10, 8, 8, 12, 60, 11, 11]):
        ws.column_dimensions[col].width = w
    w2 = wb.create_sheet("수집일별"); w2.append(["회사", "수집요청일"] + list(DG.values()))
    for r in daily:
        w2.append(r)
    w3 = wb.create_sheet("설명")
    for t in ["자료수집현황(SAAC0110) 위 표 = 수집요청일별 수집 건수. 기간 안 모든 날 합 = 수집합.",
              "전표전송현황(SAAC0108) = 항목별 미전송(가능·중복·미추천)/전표확정/확정후삭제/확정제외/전체.",
              "★두 화면 기준이 다름: 수집현황은 수집한 날, 전송현황은 기간 조건 기준(거래일로 짐작). 같은 자료를 여러 번 수집하면 수집합이 커진다.",
              "판정은 건수 비교만 — 어느 줄이 빠졌는지는 항목 화면(SAAC0103~0107)에서 줄 단위로 봐야 함.",
              "신용카드 매출·통장 열(dg031·dg051)은 짐작으로 붙인 이름.",
              "읽기만: 조회 버튼 외에는 누르지 않음."] + [f"{t} 조회기간: {a} / {b}" for t, a, b in periods]:
        w3.append([t])
    w3.column_dimensions["A"].width = 120
    wb.save(path)
    chk = load_workbook(path)["비교"]  # 재검사: 저장본 줄 수·값 대조
    back = [list(r) for r in chk.iter_rows(min_row=2, values_only=True)]
    nz = lambda rs: [[None if v == "" else v for v in r] for r in rs]  # 엑셀은 빈 글씨를 None 으로 돌려줌
    if nz(back) != nz(rows):
        raise Fail("저장본이 계산값과 다름")
    return path


def selftest():
    assert item_of_title("매출_전자세금계산서") == "전자세금계산서 매출"
    assert item_of_title("매입_신용카드") == "신용카드 매입"
    assert item_of_title("매입_현금영수증") == "현금영수증 매입"
    r = {"no_send": 60.0, "t2": 814.0, "t3": 247.0, "t6": 0, "sum_total": 1121.0}  # 엣지 매출 화면값
    assert judge(1121, r) == "같음"
    assert "중복" in judge(1130, r) and "누락" in judge(1000, r)
    assert "칸 합" in judge(1121, dict(r, t2=800.0))
    print("selftest ok")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--name", default="한미식품")
    ap.add_argument("--tags", nargs="+", default=["[엣지]", "[원천]"])
    ap.add_argument("--from", dest="mmdd", default="0101")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    from playwright.sync_api import sync_playwright
    t = Laps(); rows, daily, periods = [], [], []
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = wehago_main(ctx)
        for i, tag in enumerate(a.tags):
            if i:
                rest()
            r, d, p1, p2 = one(ctx, main, a.name, tag, a.mmdd)
            rows += r; daily += d; periods.append((tag, p1, p2))
            t.lap(tag)
    path = os.path.join(DESKTOP, f"자동전표_수집전송비교_{datetime.date.today():%Y%m%d}.xlsx")
    try:
        write(rows, daily, periods, path)
    except PermissionError:
        path = path.replace(".xlsx", f"_{time.strftime('%H%M')}.xlsx"); write(rows, daily, periods, path)
    t.lap("엑셀")
    print("\n[요약] 건수만 (금액 없음)")
    for r in rows:
        print(f"  {r[0]} {r[1]}: 수집 {r[2]} / 전체 {r[7]} → {r[9]}")
    print("저장:", path, "(저장본 다시 열어 대조 OK)")
    print(t)


if __name__ == "__main__":
    main()
