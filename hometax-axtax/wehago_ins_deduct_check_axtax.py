# -*- coding: utf-8 -*-
"""급여대장 4대보험 대조 (읽기만) — 위하고 SmartA 4대보험 예수금 월별고지내역 관리(SWSM0301) '예수금 내역' 탭.
보험마다 공단 개인별 고지 ↔ 급여자료입력 공제 ↔ 차액(고지−급여)을 회사 합계·사원별로 엑셀에 모은다. 화면지도 섹션 47.

준비: 9333 크롬에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭 하나. 고지 자료는 "4대보험 고지내역"(공단EDI 수집)이 먼저 돼 있어야 함.
사용:  python -I wehago_ins_deduct_check_axtax.py 2026-11              명단 전체 (사회보험 조회명단.xlsx, 건강보험 칸 X 제외)
       python -I wehago_ins_deduct_check_axtax.py 2026-11 --rows 2 5   명단 2·5번째 줄만
       python -I wehago_ins_deduct_check_axtax.py --selftest
저장:  바탕 화면\\4대보험 대조\\4대보험공제대조_YYYY-MM.xlsx (요약·사원별 차액 시트), 저장 뒤 다시 열어 재검사.
★누르지 않는 것: '공단EDI 수집하기', '급여자료로 반영하기'(둘 다 쓰기). 조회만 한다.
"""
import sys, os, re, time, argparse, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # -I 는 스크립트 폴더를 안 넣음
import wehago_notice_axtax as wn   # load_targets·is_login·CDP·명단 재사용
from wehago_autoslip_send_axtax import norm   # 상호 비교(괄호·주식회사 등 뺌)

sys.stdout.reconfigure(encoding="utf-8")
OUT_DIR = r"C:\Users\admin\Desktop\4대보험 대조"
# 보험 → (고지 칸, 급여 칸, 차액 칸). 건강·요양은 정산 칸(_1)도 있음. 2026-12-11 큐플러스 11월 화면과 맞춤
INS = {"국민연금": ("sum_mn_1", "amount_501", "cha1"), "건강보험": ("sum_mn_2", "amount_502", "cha2"),
       "건강정산": ("sum_mn_2_1", "amount_502_1", "cha2_1"), "장기요양": ("sum_mn_3", "amount_503", "cha3"),
       "요양정산": ("sum_mn_3_1", "amount_503_1", "cha3_1"), "고용보험": ("sum_mn_4", "amount_504", "cha4")}
YELLOW = PatternFill("solid", fgColor="FFFF99")


def n(v):
    return int(float(v or 0))


def pick(rows, m):
    """12달 응답에서 m월 줄."""
    r = [x for x in rows if str(x.get("noti_month")) == f"{m}월"]
    return r[0] if len(r) == 1 else None


def diffs(row):
    """{보험: (고지, 급여, 차액)} — 셋 다 0 인 보험은 뺌. 화면 차액 칸이 고지−급여와 다르면 멈춤(읽기 검증)."""
    out = {}
    for k, (a, b, c) in INS.items():
        g, p, d = n(row.get(a)), n(row.get(b)), n(row.get(c))
        if g - p != d:
            raise RuntimeError(f"{k} 차액 칸이 고지−급여와 다름 — 읽기 확인 필요")
        if g or p or d:
            out[k] = (g, p, d)
    return out


def candidates(main, biz, name):
    """메인 검색 → '급여' 버튼 후보 인덱스들. 하나면 그것, 여럿이면 상호가 같은 줄(autoslip pick_quick 과 같은 방식),
    같은 줄이 없으면 전부(조회만 해 보고 고지 자료 있는 쪽을 씀 — 명단 4번처럼 같은 번호로 동업·임대 두 회사)."""
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btns = main.locator("button.btn_quick:visible", has_text="급여")
    n = btns.count()
    if n <= 1:
        return list(range(n))
    rows = [btns.nth(i).evaluate("e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}") for i in range(n)]
    hit = [i for i, r in enumerate(rows) if norm(re.split(r"\d{3}-\d{2}-\d{5}", r)[0]) == norm(name)]
    return hit if len(hit) == 1 else list(range(n))


def hr_year(sa, y):
    """SmartA 홈 머리 연도 버튼을 y 로 → 바꾸기 전 연도(글자). SWSM0301 화면에선 버튼이 막혀 있어 홈에서만(명단 1번 2025로 열림, 2026-12-11)."""
    yb = sa.locator("button.ls_roundselect_btn:visible").first
    old = yb.inner_text().strip()
    if old != str(y):
        yb.click(); sa.wait_for_timeout(1500)
        sa.locator("li:visible").filter(has_text=re.compile(rf"^\s*{y}\s*$")).first.click(); sa.wait_for_timeout(5000)
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click()
        if yb.inner_text().strip() != str(y):
            raise RuntimeError(f"머리 연도를 {y} 로 못 바꿈")
    return old


def open_yesu(c, main, biz, k, y):
    """검색 결과 k번째 '급여' → SmartA 새 탭 → SWSM0301 '예수금 내역' → 사업장(코드도움 응답 사업자번호 확인). 반환 sa 또는 이유 글자."""
    btn = main.locator("button.btn_quick:visible", has_text="급여").nth(k)
    with c.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if wn.is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단 (사람이 로그인)")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    sa.year_old = hr_year(sa, y)   # 끝나면 one_place 에서 되돌림
    sa.locator("a#menu_6").click(); sa.wait_for_timeout(1500)
    sa.locator("a#SWSM0301.text_link").click(); sa.wait_for_timeout(6000)
    sa.get_by_text("예수금 내역", exact=True).first.click(); sa.wait_for_timeout(3000)
    # 사업장 코드도움 목록(canvas)은 못 읽음 → 응답으로: 사업장이 하나이고 그 사업자번호(no_biz)가 명단과 같아야 함.
    # 관리번호는 개인사업장이면 사업자번호와 다를 수 있음(명단 6·11번, 2026-12-11)
    with sa.expect_response(lambda r: "/codehelp/saupjang" in r.url, timeout=15000) as rr:
        sa.locator("div.LS_ngh_input2:visible", has_text="사업장").locator("button.WSC_LUXButton").first.click()
    places = rr.value.json()
    places = places.get("data", places) if isinstance(places, dict) else places
    sa.wait_for_timeout(1500)
    if len(places) != 1 or re.sub(r"\D", "", str(places[0].get("no_biz") or "")) != biz:
        sa.get_by_role("button", name="취소(esc)").click()
        sa.close(); return f"사업장 {len(places)}개 또는 사업자번호 다름 — 확인 필요"
    sa.get_by_role("button", name="확인(enter)").click(); sa.wait_for_timeout(3000)
    return sa


def query(sa, y, m):
    """조회연월 m~m 고르고 조회 → (월별 12달, 사원 목록, (첫 사원 코드, 상세)) 응답. 자료 없음 창이면 None."""
    sa.locator("div.fakebutton:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1500)
    # 달 목록 두 개(시작·끝) 머리의 연도를 y 로 — 기수가 지난해로 열린 회사는 지난해가 나옴(명단 1번, 2026-12-11)
    for k in range(2):
        for _ in range(5):
            head = sa.locator("button:visible", has_text="다음년").nth(k).locator("xpath=..").inner_text()
            yy = int(re.search(r"\d{4}", head).group())
            if yy == y:
                break
            sa.locator("button:visible", has_text="다음년" if yy < y else "이전년").nth(k).click(); sa.wait_for_timeout(400)
        else:
            raise RuntimeError("기간 창 연도를 못 맞춤")
    mb = sa.locator("button:visible", has_text=re.compile(rf"^{m}월$"))
    if mb.count() != 2:
        raise RuntimeError(f"기간 창 {m}월 버튼 {mb.count()}개")
    mb.nth(0).click(); sa.wait_for_timeout(400); mb.nth(1).click(); sa.wait_for_timeout(400)
    sa.locator("button:visible", has_text=re.compile("^확인$")).last.click(); sa.wait_for_timeout(1500)
    got = sa.locator("span.fakeinput:visible").all_inner_texts()
    if sum(g.strip() == f"{y}.{m:02d}" for g in got) != 2:
        raise RuntimeError(f"조회연월이 {y}.{m:02d}~{y}.{m:02d} 로 안 바뀜")
    res = []
    h = lambda r: res.append(r) if "/swsm0301/tab3_detail" in r.url else None
    sa.on("response", h)
    try:
        sa.locator("button:visible", has_text=re.compile("^조회$")).last.click()
        for _ in range(20):
            sa.wait_for_timeout(500)
            if sa.get_by_text("조회할 데이터가 존재하지 않습니다").count():
                sa.locator("button:visible", has_text=re.compile("^확인$")).last.click()
                return None
            if any("tab3_detail2" in r.url for r in res) and any("tab3_detail1" in r.url and "cd_emp=" not in r.url for r in res):
                break
        sa.wait_for_timeout(1500)
    finally:
        sa.remove_listener("response", h)
    month = next(r for r in res if "tab3_detail2" in r.url).json()
    emps = next(r for r in res if "tab3_detail1" in r.url and "cd_emp=" not in r.url).json()["data"]
    f = [r for r in res if "tab3_detail1" in r.url and "cd_emp=" in r.url]
    first = (re.search(r"cd_emp=([^&]+)", f[-1].url).group(1), f[-1].json()["data"]) if f else None
    return month, emps, first


def emp_details(sa, emps, want, first):
    """사원 상세 → {cd_emp: 12달}. 0번째는 조회 때 저절로 온 first, 나머지는 왼쪽 사원 그리드에서 ↓ 로 한 줄씩(응답 코드 확인)."""
    out = {}
    if 0 in want:
        if first is None or first[0] != str(emps[0]["cd_emp"]):
            raise RuntimeError("첫 사원 상세 응답 없음")
        out[first[0]] = first[1]
    rest = [i for i in want if i > 0]
    if not rest:
        return out
    cv = [b for b in (x.bounding_box() for x in sa.locator("canvas:visible").all()) if b and b["x"] < 400]
    if not cv:
        raise RuntimeError("사원 그리드 canvas 못 찾음")
    sa.mouse.click(cv[0]["x"] + 100, cv[0]["y"] + 51); sa.wait_for_timeout(1500)   # 첫 줄 code 칸(이미 고른 줄이라 응답 없음)
    for i in range(1, max(rest) + 1):
        with sa.expect_response(lambda r: "/swsm0301/tab3_detail1" in r.url and "cd_emp=" in r.url, timeout=15000) as rr:
            sa.keyboard.press("ArrowDown")
        code = re.search(r"cd_emp=([^&]+)", rr.value.url).group(1)
        if code != str(emps[i]["cd_emp"]):
            raise RuntimeError(f"{i}번째 줄: 고른 사원 코드가 응답과 다름 — 멈춤")
        if i in want:
            out[code] = rr.value.json()["data"]
        sa.wait_for_timeout(200)
    return out


def run_one(c, main, name, biz, y, m):
    """→ (요약 dict, [사원별 차액 줄])."""
    if len(biz) != 10:
        return {"판정": "사업자번호 없음"}, []
    if wn.is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    ks = candidates(main, biz, name)
    if not ks:
        return {"판정": "검색 결과 '급여' 버튼 없음"}, []
    res = []
    for k in ks:
        if k != ks[0]:   # 다음 후보: 검색 다시
            candidates(main, biz, name); time.sleep(3)
        res.append(one_place(c, main, biz, k, name, y, m))
    ok = [r for r in res if r[0]["판정"] in ("같음", "차액 있음")]
    if len(ks) == 1 or len(ok) == 1:
        r = ok[0] if ok else res[0]
        if len(ks) > 1:
            r[0]["판정"] += f" (검색 {len(ks)}곳 중 고지 자료 있는 곳)"
        return r
    return {"판정": f"검색 {len(ks)}곳 중 자료 있는 곳 {len(ok)}개 — 확인 필요: " + " / ".join(x[0]["판정"] for x in res)}, []


def one_place(c, main, biz, k, name, y, m):
    sa = open_yesu(c, main, biz, k, y)
    if isinstance(sa, str):
        return {"판정": sa}, []
    try:
        q = query(sa, y, m)
        if q is None:
            return {"판정": "자료 없음 — 고지 수집(4대보험 고지내역) 먼저"}, []
        month, emps, first = q
        row = pick(month, m)
        if row is None:
            return {"판정": f"월별 응답에 {m}월 줄 없음"}, []
        tot = diffs(row)
        if not any(g for g, _, _ in tot.values()):
            return {"판정": "고지 금액 없음 — 고지 수집(4대보험 고지내역) 먼저", "인원": len(emps)}, []
        want = {i for i, e in enumerate(emps) if str(e.get("yn_cha")) == "1"}
        lines = []
        if want:
            det = emp_details(sa, emps, want, first)
            for i in sorted(want):
                e = emps[i]
                r = pick(det[str(e["cd_emp"])], m)
                for k, (g, p, d) in (diffs(r) if r else {}).items():
                    if d:
                        lines.append([name, str(e["cd_emp"]), e.get("nm_krname", ""), k, g, p, d])
        any_d = any(d for _, _, d in tot.values())
        s = {"인원": len(emps), "차액사원": len(want), **{k: v for k, v in tot.items()},
             "판정": "같음" if not any_d and not want else "차액 있음"}
        return s, lines
    finally:
        if getattr(sa, "year_old", str(y)) != str(y):   # 사람이 쓰던 연도로 되돌림: 'A'(SmartA 홈) → 연도 버튼
            try:
                sa.mouse.click(29, 97); sa.wait_for_timeout(4000)
                hr_year(sa, int(sa.year_old))
            except Exception as e:
                print(f"  ※ 머리 연도를 {sa.year_old} 로 못 되돌림 — 사람이 확인: {str(e)[:60]}")
        sa.close()


def save(path, y, m, summary, lines):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "요약"
    head = ["명단", "상호", "인원", "차액 사원 수"]
    for k in INS:
        head += [f"{k} 고지", f"{k} 급여", f"{k} 차액"]
    ws.append(head + ["판정"])
    for idx, name, s in summary:
        r = [idx, name, s.get("인원"), s.get("차액사원")]
        for k in INS:
            r += list(s.get(k, (None, None, None)))
        ws.append(r + [s["판정"]])
        if s["판정"] != "같음":
            for cell in ws[ws.max_row]:
                cell.fill = YELLOW
    w2 = wb.create_sheet("사원별 차액")
    w2.append(["상호", "사원코드", "사원명", "보험", "고지", "급여자료입력", "차액(고지−급여)"])
    for l in lines:
        w2.append(l)
    for s in (ws, w2):
        for cell in s[1]:
            cell.font = Font(bold=True)
        s.freeze_panes = "A2"
        for row in s.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, int):
                    cell.number_format = "#,##0"
    ws.cell(ws.max_row + 2, 1, f"{y}년 {m}월 귀속 / 위하고 SWSM0301 예수금 내역 / 만든 때 {datetime.datetime.now():%Y-%m-%d %H:%M}")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    # 재검사: 다시 열어 사원별 줄·요약 판정이 모은 값과 같은지
    wb2 = openpyxl.load_workbook(path)
    back = [list(r) for r in wb2["사원별 차액"].iter_rows(min_row=2, values_only=True)]
    assert back == lines, "재검사: 사원별 차액 시트가 모은 값과 다름"
    judg = [r[-1] for r in wb2["요약"].iter_rows(min_row=2, max_row=1 + len(summary), values_only=True)]
    assert judg == [s["판정"] for _, _, s in summary], "재검사: 요약 판정이 다름"
    return len(back)


def selftest():
    row = {"noti_month": "11월", "sum_mn_1": 100.0, "amount_501": 100.0, "cha1": 0.0,
           "sum_mn_2": 300.0, "amount_502": 280.0, "cha2": 20.0}
    assert pick([row], 11) is row and pick([row], 10) is None
    assert diffs(row) == {"국민연금": (100, 100, 0), "건강보험": (300, 280, 20)}
    try:
        diffs({**row, "cha2": 5.0}); raise AssertionError("차액 검증 안 됨")
    except RuntimeError:
        pass
    p = os.path.join(os.environ.get("TEMP", "."), "ins_selftest.xlsx")
    assert save(p, 2026, 11, [(1, "가", {"판정": "같음"}), (2, "나", {"인원": 1, "차액사원": 1, "건강보험": (300, 280, 20), "판정": "차액 있음"})],
                [["나", "1", "갑", "건강보험", 300, 280, 20]]) == 1
    os.remove(p)
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym", nargs="?", help="YYYY-MM (귀속월)")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    y, m = map(int, a.ym.split("-"))
    t0 = time.time()
    targets = wn.load_targets(set(a.rows))
    print(f"대상 {len(targets)}곳 / {y}년 {m}월 귀속")
    summary, lines = [], []
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(wn.CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main = mains[0]; main.bring_to_front()
        for idx, name, biz in targets:
            try:
                s, ls = run_one(c, main, name, biz, y, m)
            except SystemExit:
                raise
            except Exception as e:
                s, ls = {"판정": f"오류: {str(e).splitlines()[0][:100]}"}, []
            summary.append((idx, name, s)); lines += ls
            print(f"[명단 {idx}번] {s['판정']}" + (f" (인원 {s['인원']}, 차액 사원 {s.get('차액사원', 0)}, 차액 줄 {len(ls)})" if "인원" in s else ""), flush=True)
            time.sleep(3)   # 연속 조회 사이 쉼
    path = os.path.join(OUT_DIR, f"4대보험공제대조_{y}-{m:02d}.xlsx")
    k = save(path, y, m, summary, lines)
    print(f"저장·재검사 통과: {path} (사원별 차액 {k}줄)")
    print(f"[시간] {time.time() - t0:.0f}초")


if __name__ == "__main__":
    main()
