# -*- coding: utf-8 -*-
""""급여 업로드" (도화구조) 한 번에 — 2026-12-06 11월분 작업을 정리.
  1) 업로드 파일 2개 만들기(dohwa_payroll_upload_axtax.py, 이미 있으면 그대로 씀)
  2) 위하고 SWSA0101 귀속월 지급일 목록에서 (지급일, 2.급여+상여) / (지급일, 5.추급) 줄 상태 보기
  3) --apply 일 때만: 줄 없으면 '추가입력' 버튼으로 만들고(전월복사 '아니오'), 인원 0 인 줄에 엑셀 불러오기
     — 인원 있는 줄은 '삭제후 업로드'가 지우므로 멈춤. ③ 항목 연결 안 됨·연결 안 된 사원·모르는 창이면 멈춤.
  4) dohwa_payroll_check_axtax.py 로 원본 ↔ 위하고 사람별 전체 대조(--apply 뒤, 또는 --check)
사용: python -I dohwa_payroll_wehago_axtax.py 급여.xlsx 특근.xls --month 2026-11 --day 25(또는 20261205 = 다음 달 지급) [--bank 은행.xlsx] [--etc 2] [--research 4] [--apply | --check | --wht-refresh]
  --wht-refresh = 기타소득 입력·중도정산 뒤 원천세 신고서 새로불러오기(쓰기, 손 조정 있으면 멈춤) + 저장 확인 + 전체 대조
기본(아무 것도 없으면) = 파일 만들기 + 위하고 상태 보기만. 쓰기는 사람이 '실제 업로드' 라고 한 뒤 --apply.
"""
import sys, os, re, argparse, subprocess, tempfile, warnings
import openpyxl
from playwright.sync_api import sync_playwright

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.stdout.reconfigure(encoding="utf-8")
from dohwa_payroll_upload_axtax import excel_convert, FIRMS
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
from dohwa_payroll_check_axtax import nav, wht_query, wht_rows, download_run

FIRM = SEARCH = "도화구조"   # main() 에서 --firm 으로 바꿈
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
RUNS = [("2", "2. 급여+상여", "급여"), ("5", "5. 추급", "특근추급")]   # (fg_pay, 화면 구분 글자, 파일 이름 조각)
NOT_ITEM = {"사원코드", "사원명", "지급액계", "공제액계", "차인지급액"}


def py(script, *args):
    r = subprocess.run([sys.executable, "-I", os.path.join(HERE, script), *args], capture_output=True, text=True, encoding="utf-8")
    print("\n".join(l for l in (r.stdout + r.stderr).splitlines() if "Warning" not in l and "warn(" not in l))
    return r.returncode


def file_heads(path):
    x = os.path.join(tempfile.mkdtemp(), "h.xlsx"); excel_convert(path, x, 51)
    ws = openpyxl.load_workbook(x).active
    return [str(ws.cell(1, c).value).strip() for c in range(1, ws.max_column + 1)
            if ws.cell(1, c).value and str(ws.cell(1, c).value).strip() not in NOT_ITEM
            and any(ws.cell(r, c).value for r in range(2, ws.max_row + 1))], ws.max_row - 1


def status(c, main, y, m, day):
    """지급일 목록에서 {fg: 인원 or None(줄 없음)}."""
    sa, why = open_screen(c, main, SEARCH, FIRM)
    if not sa:
        raise SystemExit(why)
    try:
        d, days = paydays(sa, y, m)
        if d is None:
            raise SystemExit(days)
        want = day   # 지급일 YYYYMMDD (main 에서 만듦)
        out = {}
        for fg, _, _ in RUNS:
            hit = [x for x in days if str(x.get("fg_pay")) == fg and re.sub(r"\D", "", str(x.get("dt_pay")))[:8] == want]
            if len(hit) > 1:
                raise SystemExit(f"지급일 {want} 구분 {fg} 줄 {len(hit)}개 — 멈춤")
            out[fg] = int(hit[0].get("num") or 0) if hit else None
        return out
    finally:
        sa.close()


def upload_one(c, main, y, m, day, fg, label, path, heads, exists):
    sa, why = open_screen(c, main, SEARCH, FIRM)
    if not sa:
        raise SystemExit(why)
    try:
        d, days = paydays(sa, y, m)
        if d is None:
            raise SystemExit(days)
        want = day   # 지급일 YYYYMMDD (main 에서 만듦)
        if exists:
            idx = [i for i, x in enumerate(days) if str(x.get("fg_pay")) == fg and re.sub(r"\D", "", str(x.get("dt_pay")))[:8] == want]
            dpr = sa.evaluate("devicePixelRatio"); box = d.locator("canvas").first.bounding_box()
            sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (idx[0] + 0.5)) / dpr); sa.wait_for_timeout(500)
            d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
            sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(2500)
        else:   # 화면지도 24: '추가입력' 버튼(키 Esc 금지) → 구분 리스트 → label → 전월복사 '아니오' → 지급일 입력 + Tab
            d.locator("button", has_text="추가입력").click(); sa.wait_for_timeout(2500)
            if fg != "1":   # 추가입력 뒤 구분 기본값이 '1. 급여'라 그때는 목록 안 엶 (태이재 2026-12-10)
                sa.locator("span.fakeinput:visible", has_text="1. 급여").first.locator(
                    "xpath=ancestor::*[.//div[contains(@class,'fakebutton') and contains(.,'리스트 열기')]][1]"
                ).locator("div.fakebutton", has_text="리스트 열기").first.click(); sa.wait_for_timeout(1200)
                o = sa.get_by_text(re.compile(rf"^\s*{fg}\.\s*{re.escape(label.split('. ')[1])}\s*$"))
                vis = [i for i in range(o.count()) if o.nth(i).is_visible()]
                if len(vis) != 1:
                    raise SystemExit(f"구분 목록에서 '{label}' {len(vis)}개 — 멈춤")
                o.nth(vis[0]).click(); sa.wait_for_timeout(1500)
            cp = sa.locator(D).filter(has_text="전월데이터를 복사하시겠습니까")
            if cp.count() == 1:
                cp.get_by_role("button", name="아니오", exact=True).click(); sa.wait_for_timeout(2000)
            sa.locator("span.fakeinput:visible").nth(2).click(); sa.wait_for_timeout(500)
            sa.keyboard.type(want, delay=80); sa.wait_for_timeout(800)
            sa.keyboard.press("Tab"); sa.wait_for_timeout(2500)
            cp = sa.locator(D).filter(has_text="전월데이터를 복사하시겠습니까")
            if cp.count() == 1:   # 구분을 안 고르면 지급일 입력 뒤에 뜰 수 있음 — 복사 안 함
                cp.get_by_role("button", name="아니오", exact=True).click(); sa.wait_for_timeout(2000)
        got = [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]]
        if got != [f"{y}.{m:02d}", label, f"{want[:4]}.{want[4:6]}.{want[6:8]}"]:
            raise SystemExit(f"화면 조건이 다름: {got} — 멈춤")
        if sa.locator(D).count():
            raise SystemExit("모르는 창: " + sa.locator(D).first.inner_text()[:120])
        # 엑셀 불러오기 (step7 순서)
        sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
        with sa.expect_file_chooser(timeout=10000) as fc:
            sa.locator("li", has_text="엑셀 불러오기").last.click()
        fc.value.set_files(path); sa.wait_for_timeout(5000)
        dlg = sa.locator(".WSC_LUXDraggableDialog:visible").filter(has_text="엑셀업로드")
        if dlg.count() != 1:
            raise SystemExit("업로드 창 안 뜸")
        dlg.get_by_text("사원코드", exact=True).first.click(); sa.wait_for_timeout(1000)
        dlg.get_by_text("엑셀제목설정").click(); sa.wait_for_timeout(2500)
        t = dlg.inner_text(); lines = [x.strip() for x in t[t.find("③"):].split("\n")]
        miss = [h for h in heads if lines.count(h) < 2]   # 엑셀제목 쪽 + 위하고 쪽 둘 다 있어야 연결됨
        if miss:
            dlg.locator("button:visible", has_text="취소").last.click(); sa.wait_for_timeout(1500)
            for b in sa.locator(D).filter(has_text="변환이 취소").all():
                b.locator("button", has_text="확인").click()
            raise SystemExit(f"③ 연결 안 된 항목 {miss} — 업로드 취소하고 멈춤")
        dlg.locator("button:visible", has_text="확인").last.click(); sa.wait_for_timeout(5000)
        link = sa.locator(D).filter(has_text="사원코드연결")
        if link.count() and "데이터가 없습니다" not in link.first.inner_text():
            raise SystemExit("연결 안 된 사원 있음 — 멈춤(창 열린 채, 사람이 확인)")
        a = sa.locator(D).filter(has_text="제외하고 변환됩니다")
        if a.count() != 1:
            raise SystemExit("변환 안내 창 없음 — 멈춤: " + " / ".join(sa.locator(D).all_inner_texts())[:200])
        a.locator("button", has_text="확인").click(); sa.wait_for_timeout(5000)
        z = sa.locator(D).filter(has_text="삭제후 업로드됩니다")
        if z.count() == 1:
            z.locator("button", has_text="확인").click(); sa.wait_for_timeout(10000)
        rest = [x[:120].replace("\n", " / ") for x in sa.locator(D).all_inner_texts()]
        if rest:
            raise SystemExit(f"업로드 뒤 남은 창: {rest}")
    finally:
        sa.close()


def cell_check(c, main, y, m, day, fg, path):
    """도화구조 밖 회사: 업로드 뒤 위하고 '엑셀 내려받기' ↔ 업로드 파일, 사원코드·항목마다 비교 → 다른 칸 목록(금액은 안 찍음)."""
    tmp = tempfile.mkdtemp()
    sa, why = open_screen(c, main, SEARCH, FIRM)
    if not sa:
        raise SystemExit(why)
    try:
        got, _ = download_run(sa, y, m, day, fg, tmp)
    finally:
        sa.close()
    if got.endswith(".xls"):
        x = os.path.join(tmp, "got.xlsx"); excel_convert(got, x, 51); got = x
    ws = openpyxl.load_workbook(got).active   # 내려받기 = 제목 2줄
    gh = {str(ws.cell(2, k).value or ws.cell(1, k).value).strip(): k for k in range(ws.max_column, 0, -1) if ws.cell(2, k).value or ws.cell(1, k).value}
    have = {str(ws.cell(r, 1).value): r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value not in (None, "합계")}
    up = os.path.join(tmp, "up.xlsx"); excel_convert(path, up, 51)
    u = openpyxl.load_workbook(up).active
    uh = {str(u.cell(1, k).value).strip(): k for k in range(1, u.max_column + 1) if u.cell(1, k).value}
    num = lambda v: round(float(str(v).replace(",", ""))) if str(v or "").replace(",", "").replace(".", "").lstrip("-").isdigit() else 0
    bad = []
    for r in range(2, u.max_row + 1):
        code = str(u.cell(r, 1).value)
        if code not in have:
            bad.append(f"사원 {code} 위하고에 없음"); continue
        for k, col in uh.items():
            if k in ("사원코드", "사원명") or k not in gh:
                continue
            if num(u.cell(r, col).value) != num(ws.cell(have[code], gh[k]).value):
                bad.append(f"사원 {code} {k}")
    extra = set(have) - {str(u.cell(r, 1).value) for r in range(2, u.max_row + 1)}
    if extra:
        bad.append(f"파일에 없는 위하고 사원 {sorted(extra)}")
    return bad, u.max_row - 1, len(uh) - 2


def manual_adjust(j):
    """신고서 저장본에 사람이 손으로 넣은 조정(전월미환급·환급신청·부표 등)이 있으면 그 칸 이름들. 새로불러오기는 이걸 지움."""
    found = [k for k, v in (j.get("header") or {}).items() if k.startswith("am") and v]
    for g, v in j.items():
        if g in ("grp1", "header"):
            continue
        for r in (v if isinstance(v, list) else [v]):
            if isinstance(r, dict):
                found += [f"{g}.{k}" for k, x in r.items() if isinstance(x, (int, float)) and x and k.startswith("am")]
    return sorted(set(found))


def refresh_wht(c, main_pg, y, m):
    """원천징수이행상황신고서(SWTA0101) 새로불러오기 = 급여·기타소득·중도정산을 다시 읽어 계산하고 저장(2026-12-06 확인: 저장 버튼 없이 저장됨).
    ① 저장본 불러와 손 조정 있는지 → 있으면 멈춤 ② [취소] 새로불러오기 ③ 다른 화면 갔다 와서 [확인] 저장본 = 새 계산인지."""
    sa, why = open_screen(c, main_pg, SEARCH, FIRM)
    if not sa:
        raise SystemExit(why)
    try:
        nav(sa, "SWTA0101")
        old = wht_query(sa, m, "확인")
        adj = manual_adjust(old)
        if adj:
            raise SystemExit(f"저장본에 손 조정 칸 {adj[:6]} — 새로불러오기하면 지워지므로 멈춤(사람 확인)")
        nav(sa, "SWYM0101"); nav(sa, "SWTA0101")
        new = wht_rows(wht_query(sa, m, "취소"))
        nav(sa, "SWYM0101"); nav(sa, "SWTA0101")
        saved = wht_rows(wht_query(sa, m, "확인"))
        o = wht_rows(old)
        print("  전:", {k: v[0] for k, v in o.items()}, "→ 후:", {k: v[0] for k, v in new.items()}, "(코드: 인원)")
        print("  저장본 = 새 계산:", saved == new)
        if saved != new:
            raise SystemExit("새로불러오기 뒤 저장본이 새 계산과 다름 — 화면에서 '저장' 확인 필요(사람)")
    finally:
        sa.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pay"); ap.add_argument("extra", nargs="?")
    ap.add_argument("--firm", default="도화구조", choices=list(FIRMS))
    ap.add_argument("--month", required=True); ap.add_argument("--day", required=True, help="DD(귀속월 안) 또는 YYYYMMDD(다음 달 지급, 태이재)")
    ap.add_argument("--bank"); ap.add_argument("--etc"); ap.add_argument("--research")
    g = ap.add_mutually_exclusive_group(); g.add_argument("--apply", action="store_true"); g.add_argument("--check", action="store_true")
    g.add_argument("--wht-refresh", action="store_true", help="신고서 새로불러오기(쓰기) 뒤 전체 대조 — 사람이 시킬 때만")
    ap.add_argument("--replace", action="store_true", help="--apply 와 함께: 인원 있는 줄도 지우고 다시 올림 — 사람이 정했을 때만")
    a = ap.parse_args()
    global FIRM, SEARCH, RUNS
    FIRM, SEARCH = FIRMS[a.firm]["name"], FIRMS[a.firm]["search"]
    RUNS = FIRMS[a.firm].get("runs", RUNS)
    if not a.extra:
        RUNS = [r for r in RUNS if r[0] != "5"]   # 특근 파일 없으면 추급 줄 없음
    if a.firm != "도화구조" and (a.check or a.wht_refresh):
        sys.exit(f"{a.firm}: --check·--wht-refresh 는 아직 도화구조 전용")
    y, m = map(int, a.month.split("-"))
    pd = a.day if len(a.day) == 8 else f"{y}{m:02d}{int(a.day):02d}"   # 지급일 YYYYMMDD
    folder = os.path.dirname(os.path.abspath(a.pay))
    files = {fg: os.path.join(folder, f"{FIRM}_{a.month}_{tag}_업로드.xls") for fg, _, tag in RUNS}
    chk = [a.pay, a.extra, "--month", a.month, "--day", str(a.day)] + sum(
        ([f"--{k}", v] for k, v in (("bank", a.bank), ("etc", a.etc), ("research", a.research)) if v), [])
    if a.check:
        sys.exit(py("dohwa_payroll_check_axtax.py", *chk))
    if a.wht_refresh:
        print(f"== 원천징수이행상황신고서 {y}.{m:02d} 새로불러오기")
        with sync_playwright() as p:
            c = p.chromium.connect_over_cdp(CDP).contexts[0]
            refresh_wht(c, [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0], y, m)
        print("== 원본 ↔ 위하고 전체 대조")
        sys.exit(py("dohwa_payroll_check_axtax.py", *chk))

    print("== 1) 업로드 파일")
    if all(os.path.exists(f) for f in files.values()):
        print("이미 있음 — 그대로 씀:", *[os.path.basename(f) for f in files.values()])
    elif any(os.path.exists(f) for f in files.values()):
        sys.exit("한쪽 파일만 있음 — 사람이 확인")
    elif py("dohwa_payroll_upload_axtax.py", a.pay, *([a.extra] if a.extra else []), "--month", a.month, "--firm", a.firm):
        sys.exit("파일 만들기 실패")
    heads = {fg: file_heads(f) for fg, f in files.items()}

    print(f"== 2) 위하고 귀속 {y}.{m:02d} 지급일 {pd} 상태")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_pg = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
        st = status(c, main_pg, y, m, pd)
        for fg, label, _ in RUNS:
            n_file = heads[fg][1]
            now = "줄 없음 → 추가입력으로 만듦" if st[fg] is None else f"줄 있음 인원 {st[fg]}"
            print(f"  {label}: 파일 {n_file}명 / 위하고 {now}")
        busy = [label for fg, label, _ in RUNS if st[fg]]
        if not a.apply:
            print("미리보기 끝 — 위하고에 쓴 것 없음." + (f" ★인원 있는 줄 {busy}: 업로드하면 지워지고 다시 올라감 — 사람이 정할 것" if busy else ""))
            return
        if busy and not a.replace:
            sys.exit(f"인원 있는 줄 {busy} — '삭제후 업로드'로 지워지므로 멈춤(사람이 위하고에서 확인)")
        print("== 3) 업로드")
        for fg, label, _ in RUNS:
            upload_one(c, main_pg, y, m, pd, fg, label, files[fg], heads[fg][0], st[fg] is not None)
            print(f"  {label}: 업로드 끝"); main_pg.wait_for_timeout(3000)
        st2 = status(c, main_pg, y, m, pd)
        for fg, label, _ in RUNS:
            print(f"  {label}: 위하고 인원 {st2[fg]} / 파일 {heads[fg][1]} → {'같음' if st2[fg] == heads[fg][1] else '다름'}")
        if a.firm != "도화구조":   # 전체 대조(은행·신고서 등)는 도화구조 전용 → 사람·항목 칸 대조만
            print("== 4) 위하고 내려받기 ↔ 업로드 파일 칸 대조")
            allbad = []
            for fg, label, _ in RUNS:
                bad, n_p, n_k = cell_check(c, main_pg, y, m, pd, fg, files[fg])
                print(f"  {label}: {n_p}명 × {n_k}항목 → {'전부 같음' if not bad else '다름 ' + str(bad[:20])}")
                allbad += bad
            sys.exit(1 if allbad else 0)
    print("== 4) 원본 ↔ 위하고 전체 대조")
    sys.exit(py("dohwa_payroll_check_axtax.py", *chk))


if __name__ == "__main__":
    main()
