# -*- coding: utf-8 -*-
"""명령: "회계전표처리" (2026-12-03 사용자 지정, CLAUDE.md·메모리·화면지도 섹션 18)
위하고 SmartA 회계전표처리(SWSA0106) — 전표발생일이 빈 줄(미추가)을 전표추가. 화면지도 섹션 18.
대상: '2026귀속 연말정산 및 지급명세서.xlsx' 시트의 거래처 (상호 C3 → 명단 사업자번호).
탭 근로소득·일용급여·사업소득 순서, 귀속 2026.01~12. 조회할 데이터가 없으면 다음 탭.
'전월처럼': 빈 줄의 계정과목(Code)을 같은 구분의 앞 달(전표 있는 줄)과 비교, 다르면 Code 칸을 앞 달 값으로 고쳐
  (편집칸 값 확인 → 입력 → PUT 저장) 다시 조회로 검증한 뒤 추가. 앞 달 전표가 없으면 안 함(사람 확인).
시간 단축: 줄 상세는 마지막 미추가 줄까지만 읽는다. (주)한미식품 제외(SKIP).
⚠ 쓰기 동작. 기본은 --dry: 전표추가 창까지 열고 날짜만 확인한 뒤 '취소(esc)' 버튼. Esc 키는 쓰지 않는다.
사용: python -I wehago_slip_add_axtax.py --dry [--sheets 1 3]
      python -I wehago_slip_add_axtax.py          (실제 추가 — 사람이 '실제 추가' 라고 한 뒤에만)
"""
import sys, os, re, time, argparse, datetime
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import XLSX, norm, biz_of, open_screen, alive_dialogs, close_alerts

sys.stdout.reconfigure(encoding="utf-8")
TABS = {"근로소득": "/swsa0106/?", "일용급여": "/swsa0106/ilyoung/?", "사업소득": "/swsa0106/etc/?"}  # 조회 응답 주소
YM_FROM, YM_TO = "202601", "202612"
SKIP = {"(주)한미식품"}  # 시트 이름 — 이 작업에서 제외 (2026-12-03 사용자 지정)
# 앞 달 전표가 없을 때 쓸 계정 — 시트 이름 → {항목명: 계정코드} (2026-12-04 사용자 지정: 미지급으로 추가)
NO_PREV = {"트레이드콤코리아": {"실지급액": "253"}}


class Fail(Exception):
    pass


class Reopen(Fail):
    """전표추가 뒤 다시 조회해도 첫 줄 상세가 안 옴 — 탭을 닫고 회사를 새로 열면 된다 (2026-12-04 확인)."""


def body(resp):
    j = resp.json()
    return j.get("resultData", j) if isinstance(j, dict) else {}


def accounts(detail):
    """상세 응답 → {(차대, 항목명): 계정코드}. 지급항목(차변)·공제항목(대변) 표."""
    out = {}
    for rows in (detail or {}).values():
        for x in rows if isinstance(rows, list) else []:
            for side in ("cha", "dae"):
                nm = x.get(f"nm_isu{side}")
                if nm and x.get("cd_acctit"):
                    out[(side, nm)] = x["cd_acctit"]
    return out


def query_tab(sa, tab):
    sa.get_by_role("button", name=tab, exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(1500)
    bad = close_alerts(sa)
    if bad:
        raise Fail(f"{tab} 탭 모르는 창: {bad}")
    sa._seen = []
    with sa.expect_response(lambda r: TABS[tab] in r.url and r.request.method == "GET", timeout=25000) as rr:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    sa.wait_for_timeout(1500)
    q = rr.value.url
    if f"ym_rvrs={YM_FROM}" not in q or f"ym_rvrs_to={YM_TO}" not in q:
        raise Fail(f"{tab} 귀속년월이 {YM_FROM}~{YM_TO} 가 아님")
    rows = body(rr.value).get("grp1") or []
    bad = close_alerts(sa)   # '조회할 데이터가 존재하지 않습니다' 는 닫힘
    if bad:
        raise Fail(f"{tab} 조회 뒤 모르는 창: {bad}")
    for r in rows:
        if "dt_isu" not in r or "ym_rvrs" not in r or "dt_pay" not in r:
            raise Fail(f"{tab} 줄 칸 이름이 다름: {sorted(r)}")
    return rows


def walk_details(sa, rows, upto):
    """첫 줄부터 upto 줄까지 아래 화살표로 내려가며 줄마다 상세(계정) 응답을 받는다 (뒤 줄은 안 봄 — 시간 단축).
    응답의 귀속월·지급일로 줄을 검증. 끝나면 upto 줄이 골라져 있다."""
    det = []
    for i, r in enumerate(rows[:upto + 1]):
        def match(resp):
            return "/swsa0106/" in resp.url and "/list" in resp.url and resp.request.method == "GET" \
                and f"ym_rvrs={r['ym_rvrs']}" in resp.url and f"dt_pay={r['dt_pay']}" in resp.url
        if i == 0:   # 조회하면 첫 줄이 골라지고 상세가 이미 온다 — 그 응답을 쓰고, 첫 줄을 눌러 표에 초점만 준다
            first = [x for x in sa._seen if match(x)]
            if first:
                sa.mouse.click(100, 266); sa.wait_for_timeout(800)
                det.append(body(first[-1])); continue
            # 추가 뒤 다시 조회하면 첫 줄 상세가 안 온다 (첫 줄이 이미 골라진 상태로 짐작) — 둘째 줄을 눌렀다가 첫 줄로 돌아와 받는다
            try:
                if len(rows) > 1:
                    sa.mouse.click(100, 266 + 28); sa.wait_for_timeout(1500)
                with sa.expect_response(match, timeout=8000) as rr:
                    sa.mouse.click(100, 266)
            except Exception:
                raise Reopen("첫 줄 상세 응답 없음")
            det.append(body(rr.value)); sa.wait_for_timeout(400); continue
        with sa.expect_response(match, timeout=15000) as rr:
            sa.keyboard.press("ArrowDown")
        det.append(body(rr.value))
        sa.wait_for_timeout(400)
    return det


def add_slip(sa, r, dry):
    """지금 골라진 줄(r)에 전표추가. 창의 전표발생일이 지급월일과 같아야 진행."""
    sa.get_by_role("button", name="전표추가", exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(1500)
    ds = [d for d in alive_dialogs(sa) if "전표발생일" in d.inner_text()]
    if len(ds) != 1:
        raise Fail(f"전표추가 창 {len(ds)}개 — 멈춤 ({close_alerts(sa) or ''})")
    dlg = ds[0]
    shown = re.sub(r"\D", "", dlg.locator(".fake_inputbox, input").first.inner_text() or dlg.locator("input").first.input_value())
    if shown != r["dt_pay"]:
        dlg.get_by_role("button", name="취소(esc)").click(); sa.wait_for_timeout(800)
        raise Fail(f"전표발생일 칸 {shown} ≠ 지급월일 {r['dt_pay']} — 취소함")
    if dry:
        dlg.get_by_role("button", name="취소(esc)").click(); sa.wait_for_timeout(800)
        return "추가 예정(dry)"
    try:
        with sa.expect_response(lambda x: "/swsa0106/slip" in x.url and x.request.method == "POST", timeout=10000) as rr:
            dlg.get_by_role("button", name="전표추가(tab)").click()
    except Exception:
        # 예: "전표발생일(2026-12-28)은 회계기간(27기 2025)에 포함되지 않습니다" — 새 기수가 없음. 확인으로 닫고 사람에게
        ds = [d for d in alive_dialogs(sa) if "전표추가(tab)" not in d.inner_text()]   # 안내창 (전표추가 창 말고)
        msg = ds[-1].inner_text().strip().splitlines()[0][:90] if ds else "응답·창 없음"
        if ds and "회계기간" in msg:
            ds[-1].get_by_role("button", name="확인").click(); sa.wait_for_timeout(800)
            for d in alive_dialogs(sa):
                if "전표발생일" in d.inner_text():
                    d.get_by_role("button", name="취소(esc)").click(); sa.wait_for_timeout(800)
            raise Fail(f"추가 안 됨 — {msg} (사람 확인: 회계기수)")
        raise Fail(f"전표추가 응답 없음 — {msg}")
    sa.wait_for_timeout(1500)
    done = [d for d in alive_dialogs(sa) if "전표 추가가 완료" in d.inner_text()]
    if rr.value.status != 200 or len(done) != 1:
        raise Fail(f"전표추가 응답 {rr.value.status}, 완료 창 {len(done)}개 — 멈춤")
    done[0].get_by_role("button", name="확인").click(); sa.wait_for_timeout(1000)
    return "추가함"


# 오른쪽 두 표의 Code 칸 (CSS 좌표, 창 1536 폭 기준 — 시연 2026-12-03). 줄 i 는 y + 28*i
CODE_X = {"cha": 644, "dae": 1172}
CODE_Y0, ROW_H = 322, 28


def positions(detail):
    """{(차대, 항목명): 표 안 줄 번호} — 응답 목록 순서 = 표 순서 (짐작, 고친 뒤 다시 조회로 검증)."""
    out = {}
    for side, grp in (("cha", "grp2"), ("dae", "grp3")):
        for n, x in enumerate((detail or {}).get(grp) or []):
            out[(side, x.get(f"nm_isu{side}"))] = n
    return out


def fix_code(sa, side, row, old, new):
    """Code 칸을 눌러 편집칸 값이 old 인지 확인한 뒤에만 new 를 넣고 Enter → PUT 저장 응답 확인."""
    # 첫 줄 Code 칸을 눌러 그 표를 잡고, 그리드 기능으로 row 줄로 옮긴다 (줄이 많으면 아래 줄은 표 밖으로 스크롤돼 좌표로 못 누름, 2026-12-07 도화구조)
    sa.mouse.click(CODE_X[side], CODE_Y0); sa.wait_for_timeout(1000)
    sa.evaluate(f"""() => {{ const g = Grids.getActiveGrid(); g.cancel();
        const col = g.columnByField('cd_acctit').name;   // 누른 칸이 아니라 필드로 — 창 폭이 바뀌면 좌표가 옆 칸(공제명)을 누름 (2026-12-23)
        g.setCurrent({{itemIndex: {row}, column: col}}); g.showEditor(); }}"""); sa.wait_for_timeout(800)
    el =sa.evaluate("() => { const e = document.activeElement; return {tag: e.tagName, id: e.id, type: e.type || '', v: e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null}; }")
    if el["tag"] != "INPUT" or (el["v"] or "").strip() != old:
        sa.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "전표추가", "code_fail.png"))
        raise Fail(f"Code 칸 편집 확인 실패 ({el['tag']} {el['id']}, 값 {el['v']!r} ≠ {old}) — 아무것도 안 씀")
    sa.keyboard.press("Control+A"); sa.keyboard.type(new, delay=80)
    sa.wait_for_timeout(1500)   # 추천 목록(코드 계정명)이 뜬 뒤에 Enter 해야 저장된다 (바로 Enter 는 PUT 안 나감, 2026-12-04 확인)
    with sa.expect_response(lambda x: "/swsa0106/" in x.url and x.request.method == "PUT", timeout=15000) as rr:
        sa.keyboard.press("Enter")
    sa.wait_for_timeout(1500)
    bad = close_alerts(sa)
    if rr.value.status != 200 or bad:
        raise Fail(f"계정 저장 응답 {rr.value.status} {bad or ''} — 멈춤")
    # 응답 grp4 = 바뀐 분개. 고친 값은 다시 조회하면 원래대로 돌아오므로(2026-12-04 확인) 여기서 검증하고 바로 전표추가한다
    codes = [x.get("cd_acctit") for x in body(rr.value).get("grp4") or [] if x.get("fg_name") == ("차변" if side == "cha" else "대변")]
    if new not in codes:
        raise Fail(f"계정 저장 뒤 분개에 {new} 없음 ({codes}) — 멈춤")


def scan(sa, tab, sheet=""):
    """조회 → 줄마다 상세 → 미추가 줄별 (i, 앞달 j, 다른 계정 {key: (지금, 앞달)})."""
    rows = query_tab(sa, tab)
    todo = [i for i, r in enumerate(rows) if not str(r.get("dt_isu") or "").strip()]
    if not todo:
        return rows, None, []
    det = walk_details(sa, rows, max(todo))
    out = []
    for i in todo:
        prev = [j for j in range(i - 1, -1, -1) if str(rows[j].get("dt_isu") or "").strip() and rows[j].get("fg_name") == rows[i].get("fg_name")]
        a, b = accounts(det[i]), accounts(det[prev[0]]) if prev else {}
        if not prev and sheet in NO_PREV:   # 앞 달이 없으면 사람이 정한 계정을 앞 달 값처럼 쓴다
            b = {k: NO_PREV[sheet][k[1]] for k in a if k[1] in NO_PREV[sheet]}
            prev = [-1] if b else []
        out.append((i, prev[0] if prev else None, a, {k: (a[k], b[k]) for k in a if k in b and a[k] != b[k]}))
    return rows, det, out


def goto_row(sa, cur, i):
    for _ in range(abs(cur - i)):
        sa.keyboard.press("ArrowUp" if i < cur else "ArrowDown"); sa.wait_for_timeout(600)
    sa.wait_for_timeout(1000)


def tag(r):
    return f"{r['ym_rvrs'][:4]}-{r['ym_rvrs'][4:]} 지급{r['dt_pay'][4:6]}-{r['dt_pay'][6:]} {r.get('fg_name') or ''}"


DONE = set()   # (시트, 탭, 귀속월, 지급일, 구분) — 이번 실행에서 추가한 줄. 다시 열어도 빈칸이면 멈춤 (두 번 추가 방지)


def step_to(sa, rows, cur, i):
    """cur 줄에서 i 줄(아래)까지 화살표로 내려간다. 줄마다 그 줄의 상세 응답이 와야 한다 (줄 검증).
    추가 직후엔 초점이 왼쪽 표에 없을 수 있다 — 응답이 안 오면 Reopen (회사를 새로 열어 이어감)."""
    for k in range(cur + 1, i + 1):
        r = rows[k]
        try:
            with sa.expect_response(lambda x: "/swsa0106/" in x.url and "/list" in x.url and x.request.method == "GET"
                                    and f"ym_rvrs={r['ym_rvrs']}" in x.url and f"dt_pay={r['dt_pay']}" in x.url, timeout=6000):
                sa.keyboard.press("ArrowDown")
        except Exception:
            raise Reopen("추가 뒤 다음 줄로 못 내려감")
        sa.wait_for_timeout(400)


def do_tab(sa, tab, dry, log, sheet=""):
    """조회 한 번 → 위에서부터 미추가 줄마다 (계정 고치기 →) 전표추가 → 화살표로 다음 미추가 줄.
    다음 줄로 못 내려가면 Reopen → 회사를 새로 열어 남은 줄부터 (추가한 줄은 전표발생일이 채워져 있어야 함)."""
    rows, det, items = scan(sa, tab, sheet)
    if not items:
        log(f"  {tab}: 줄 {len(rows)}, 미추가 0"); return
    key = lambda i: (sheet, tab, rows[i]["ym_rvrs"], rows[i]["dt_pay"], rows[i].get("fg_name"))
    for i, *_ in items:
        if key(i) in DONE:
            raise Fail(f"{tag(rows[i])} 전표추가 했는데 다시 조회해도 전표발생일 빈칸 — 멈춤")
    posted = {j for j, r in enumerate(rows) if str(r.get("dt_isu") or "").strip()}
    after = {}   # 이번에 추가한 줄의 계정 (고친 값 반영) — 다음 줄의 '앞 달'
    cur = len(det) - 1
    for i, j, a, diff in items:
        r = rows[i]
        if not a:
            log(f"  {tab} {tag(r)}: 분개 내용 없음(상세 비어 있음) — 안 함 (사람 확인)"); continue
        pj = [x for x in range(i - 1, -1, -1) if x in posted and rows[x].get("fg_name") == r.get("fg_name")]
        if pj and pj[0] in after:   # 바로 앞에 이번에 추가한 줄이 있으면 그 계정을 기준으로
            b = after[pj[0]]; diff = {k: (a[k], b[k]) for k in a if k in b and a[k] != b[k]}
        elif j is None:
            log(f"  {tab} {tag(r)}: 같은 구분의 앞 달 전표 없음 — 안 함 (사람 확인)"); continue
        if dry:
            if diff:
                log(f"  {tab} {tag(r)}: 계정 다름 {[f'{k[1]} {v[0]}→앞달 {v[1]}' for k, v in diff.items()]} — 고친 뒤 추가 예정(dry)")
            else:
                goto_row(sa, cur, i); cur = i
                log(f"  {tab} {tag(r)}: {add_slip(sa, r, True)}")
            continue
        if i > cur:
            step_to(sa, rows, cur, i)
        else:
            goto_row(sa, cur, i)
        cur = i
        pos = positions(det[i])
        for k, (now, want) in diff.items():   # 고친 뒤 다시 조회하지 않고 바로 추가 (조회하면 원래 계정으로 돌아옴)
            fix_code(sa, k[0], pos[k], now, want)
            log(f"  {tab} {tag(r)}: {k[1]} 계정 {now} → {want} (앞달) 고침")
        log(f"  {tab} {tag(r)}: {add_slip(sa, r, False)}")
        DONE.add(key(i)); posted.add(i)
        after[i] = {**a, **{k: v[1] for k, v in diff.items()}}
        time.sleep(1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--sheets", type=int, nargs="*", default=[])
    a = ap.parse_args()
    roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or "")))
              for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
    wb = openpyxl.load_workbook(XLSX, data_only=True, read_only=True)
    outdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "전표추가")
    os.makedirs(outdir, exist_ok=True)
    logf = open(os.path.join(outdir, f"전표추가_{'dry_' if a.dry else ''}{datetime.datetime.now():%m%d_%H%M}.txt"), "w", encoding="utf-8")

    def log(s):
        print(s, flush=True); logf.write(s + "\n"); logf.flush()

    log(f"{'[dry — 추가 안 함]' if a.dry else '[실제 추가]'} {datetime.datetime.now():%Y-%m-%d %H:%M}")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main_pg = mains[0]
        for k, ws in enumerate(wb.worksheets, 1):
            want = norm(ws.cell(3, 3).value)
            if (a.sheets and k not in a.sheets) or not want or ws.title == "양식":
                continue
            if ws.title in SKIP or "플레이모도" in ws.title.replace(" ", ""):  # 플레이모도클럽·정자점 전 작업 제외(2026-12-21)
                log(f"[시트 {k}] {ws.title} — 제외 (사용자 지정)"); continue
            log(f"[시트 {k}] {ws.title}")
            biz, _ = biz_of(ws, roster)
            main_pg.bring_to_front()
            def open_sa():
                main_pg.bring_to_front()
                sa, why = open_screen(c, main_pg, biz, want, menu="SWSA0106")
                if sa:
                    sa._seen = []
                    sa.on("response", lambda x, sa=sa: sa._seen.append(x) if "/swsa0106/" in x.url else None)
                return sa, why
            sa, why = open_sa()
            if not sa:
                log(f"  안 함: {why}"); continue
            try:
                for tab in TABS:
                    for _ in range(40):
                        retry = False
                        try:
                            do_tab(sa, tab, a.dry, log, ws.title); break
                        except Reopen:   # 회사를 새로 열고 같은 탭을 이어서 (고치다 만 계정은 새로 열면 원래대로)
                            retry = True
                        except Fail as e:
                            log(f"  {tab}: 멈춤 — {e}")
                        except Exception as e:
                            log(f"  {tab}: 멈춤 — 예상 못 한 오류 {str(e).splitlines()[0][:80]}")
                        sa.close(); time.sleep(2)   # 남은 창이 다음 탭을 막지 않도록 새로 연다
                        sa, why = open_sa()
                        if not sa:
                            raise Fail(f"다시 열기 실패: {why}")
                        if not retry:
                            break
                    else:
                        log(f"  {tab}: 40번 다시 열어도 안 끝남 — 멈춤")
            except Fail as e:
                log(f"  멈춤 — {e}"); sa = None
            finally:
                if sa:
                    sa.close()
            time.sleep(3)
    log("끝")


if __name__ == "__main__":
    main()
