"""급여대장 — 사회보험 조회명단 회사의 그 달 급여자료입력 점검·전월복사·4대보험 공제 반영·급여대장/급여명세서 PDF (2026-12-21, 화면지도 섹션 62)

순서 (명령 "급여대장"):
  1) python -I wehago_payroll_ledger_axtax.py YYYY-MM                 점검(읽기): 지급일 있나 + 고지↔급여 공제 대조 → 다음 할 일 출력
  2) ... YYYY-MM --copy 24                                          ★쓰기: 그 달이 빈 곳 전월복사(구분 2.급여+상여) — 사람 승인 뒤
  3) ... YYYY-MM --reflect 10 12 19 [--nps]                         ★쓰기: SWSM0301 '급여자료로 반영하기'(고지대로) → 재조회 차액 0 확인
                                                                       국민연금은 반영 창 기본이 빠짐 → 국민연금 차액 있는 곳만 --nps
  4) ... YYYY-MM --pdf [번호…] [--redo]                              화면(마우스) 사용 ~40초/곳: 급여대장 → 사회보험 회사 폴더, 급여명세서(근로기준1) → 바탕화면\\M월분 급여명세서
  4-1) ... YYYY-MM --done [번호…]                                  ★쓰기: 급여자료입력 그 달 지급일 '완료'(PUT swsa0101/magam, yn_close 1 재확인)
  5) ... YYYY-MM --also-slip 3 11 16 19                             급여대장 사본을 명세서 폴더에도 (사용자 요청 회사)
  6) "급여대장 출력" ... YYYY-MM --print [번호…] [--dry]             사회보험 회사 폴더 파일(pdf·xlsx)만 삼성 프린터 파일마다 1부, 잘리지 않게
                                                                       (PDF=알PDF 화면 사용 ~15초/파일, 엑셀=한 장 맞춤·저장 안 함). --dry 는 목록만
제외: 한국대학봉사회·큐플러스·플레이모도(EXCLUDE). 고지 미수집이면 wehago_notice_axtax.py 먼저.
"""
import sys, os, re, json, time, shutil, argparse, subprocess, ctypes, tempfile
from ctypes import wintypes
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import pdfplumber
import wehago_notice_axtax as wn
import wehago_ins_deduct_check_axtax as w
from wehago_autoslip_send_axtax import norm
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP

EXCLUDE = ("한국대학봉사회", "큐플러스", "플레이모도")
DESK = r"C:\Users\admin\Desktop"
STATE = r"C:\hometax-axtax\급여대장_작업"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"


def targets(rows=()):
    return [t for t in wn.load_targets(set(rows)) if not any(e in t[1] for e in EXCLUDE)]


def main_tab(c):
    ms = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(ms) != 1:
        raise SystemExit(f"위하고 메인 탭 {len(ms)}개 — 하나만 열어 두세요")
    if wn.is_login(ms[0]):
        raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
    for x in ms[0].locator("button.mainDialog2__close:visible").all():   # 메인 광고 창이 클릭을 막음
        x.click(); ms[0].wait_for_timeout(800)
    return ms[0]


def close_smarta(c):
    for x in c.pages:
        if "smarta" in x.url: x.close()


def pay_list(c, main, biz, y, m):
    """그 달 지급일 목록(읽기). 탭은 닫음 — 한 탭에서 두 번 열면 목록이 구분으로 걸러짐."""
    sa, why = open_screen(c, main, biz, "")
    if not sa:
        return why
    try:
        d, rows = paydays(sa, y, m)
        return rows if d else rows   # d 없으면 rows 는 이유 문자열
    finally:
        sa.close()


# ---------- 1) 점검 ----------
def plan(y, m, rows):
    t0 = time.time(); os.makedirs(STATE, exist_ok=True)
    out = {}
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = main_tab(c)
        for idx, name, biz in targets(rows):
            r = {"상호": name}
            try:
                pl = pay_list(c, main, biz, y, m)
                r["지급일"] = [(x.get("dt_pay"), x.get("fg_pay"), x.get("num"), x.get("yn_close")) for x in pl] if isinstance(pl, list) else pl
                time.sleep(3)
                if isinstance(pl, list) and pl:
                    s, _ = w.run_one(c, main, name, biz, y, m)
                    r["공제"] = s["판정"]
                    r["차액보험"] = [k for k, v in s.items() if isinstance(v, tuple) and v[2]]
                else:
                    r["공제"] = "급여 없음 — 대조 안 함"
            except SystemExit:
                raise
            except Exception as e:
                r["공제"] = "오류: " + (str(e).splitlines() or [repr(e)])[0][:100]
            finally:
                close_smarta(c)
            out[idx] = r
            pd = r["지급일"]
            print(f"[{idx}] 지급일 {pd if isinstance(pd, str) else [x[0] + ('(마감)' if str(x[3]) == '1' else '') for x in pd] or '없음'} | 공제 {r['공제']} {r.get('차액보험') or ''}", flush=True)
            time.sleep(3)
    json.dump(out, open(os.path.join(STATE, f"{y}-{m:02d}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    empty = [i for i, r in out.items() if r["지급일"] == []]
    diff = [i for i, r in out.items() if r["공제"].startswith("차액 있음")]
    nps = [i for i in diff if "국민연금" in out[i]["차액보험"]]
    other = [i for i, r in out.items() if r["지급일"] and not r["공제"].startswith(("같음", "차액 있음"))]
    print("\n[다음 할 일]")
    print(f"  전월복사 후보(그 달 비었음): {empty} → 승인 뒤 --copy, 복사 뒤 고지 재수집(wehago_notice)·이 점검 다시")
    print(f"  공제 차액: {diff} → 승인 뒤 --reflect (국민연금 차액 {nps} 은 --nps 로 따로)")
    print(f"  손으로 볼 곳(고지 없음·후보 여럿·오류): {other}")
    print(f"  그다음 --pdf (화면 사용)\n[시간] {time.time() - t0:.0f}초")


# ---------- 2) 전월복사 ----------
def copy_prev(y, m, rows):
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = main_tab(c)
        for idx, name, biz in targets(rows):
            pm_y, pm = (y, m - 1) if m > 1 else (y - 1, 12)
            prev = pay_list(c, main, biz, pm_y, pm); time.sleep(3)
            if not isinstance(prev, list) or len(prev) != 1 or str(prev[0].get("fg_pay")) != "2":
                # shortcut: 구분 2.급여+상여 1건일 때만 확인됨(24번) — 다른 구분이 나오면 그때 화면 보고 넣기
                print(f"[{idx}] 전월 지급일 {prev if not isinstance(prev, list) else [(x.get('dt_pay'), x.get('fg_pay')) for x in prev]} — 구분2 한 건이 아니라 멈춤"); continue
            sa, why = open_screen(c, main, biz, "")
            if not sa:
                print(f"[{idx}] 열기 실패 {why}"); continue
            try:
                d, cur = paydays(sa, y, m)
                if not d or cur:
                    print(f"[{idx}] 그 달 지급일 {cur} — 비어 있지 않아 복사 안 함"); continue
                d.get_by_role("button", name="추가입력").click(); sa.wait_for_timeout(2500)
                fi = [t.strip() for t in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]]
                assert fi == [f"{y}.{m:02d}", "1. 급여", ""], f"추가입력 뒤 조건 이상 {fi}"
                sa.locator("div.fakebutton:visible", has_text="리스트 열기").first.click(); sa.wait_for_timeout(1200)
                sa.locator("li:visible", has_text=re.compile(r"^\s*2\.\s*급여\+상여\s*$")).first.click(); sa.wait_for_timeout(2000)
                dl = sa.locator(DLG).filter(has_text="전월데이터를 복사하시겠습니까")
                assert dl.count() == 1, "전월복사 창 없음"
                dl.locator("button:visible", has_text="예(enter)").click(); sa.wait_for_timeout(3000)
            except Exception as e:
                print(f"[{idx}] 오류 {(str(e).splitlines() or [repr(e)])[0][:100]}"); continue
            finally:
                sa.close()
            time.sleep(3)
            chk = pay_list(c, main, biz, y, m)   # 새 탭으로 저장 확인
            print(f"[{idx}] 복사 뒤 {y}.{m} 지급일 {[(x.get('dt_pay'), x.get('num')) for x in chk] if isinstance(chk, list) else chk} (전월 퇴사·연말정산자는 복사 안 됨)", flush=True)
            time.sleep(3)


# ---------- 3) 공제 반영 ----------
def _lab(d, t):
    return d.locator("label:visible").filter(has_text=t).first


def _on(d, t):   # 체크되면 label 안에 파란 체크(polygon) — input.checked 는 늘 false
    return _lab(d, t).locator("polygon").count() > 0


def reflect(y, m, rows, nps):
    want = {"건강보험, 장기요양보험": True, "고용보험": True, "국민연금": nps}
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = main_tab(c)
        for idx, name, biz in targets(rows):
            ks = w.candidates(main, biz, name)
            if len(ks) != 1:
                print(f"[{idx}] 검색 후보 {len(ks)}개 — 건너뜀(손으로)"); continue
            sa = w.open_yesu(c, main, biz, ks[0], y)
            if isinstance(sa, str):
                print(f"[{idx}] {sa}"); continue
            try:
                q = w.query(sa, y, m)
                before = [k for k, v in w.diffs(w.pick(q[0], m)).items() if v[2]]
                if not before:
                    print(f"[{idx}] 차액 없음 — 반영 안 함"); continue
                sa.locator("button:visible", has_text="급여자료로 반영하기").click(); sa.wait_for_timeout(2500)
                d0 = sa.locator(DLG).filter(has_text="급여자료입력의 공제 금액으로 반영합니다")
                assert d0.count() == 1, "첫 확인 창 없음"
                d0.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).click(); sa.wait_for_timeout(3000)
                d = sa.locator(DLG).filter(has_text="급여자료입력 반영 항목")
                assert d.count() == 1, "반영 창 없음"
                d.locator("div.fakebutton:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1200)
                sa.locator("button:visible", has_text=re.compile(rf"^{m}월$")).last.click(); sa.wait_for_timeout(1200)
                assert f"{y}.{m:02d}" in d.inner_text().replace(" ", "") or d.locator("span.fakeinput:visible").first.inner_text().strip() in (f"{y}.{m}", f"{y}.{m:02d}"), "귀속월 안 바뀜"
                for t in want:
                    if _on(d, t) != want[t]:
                        _lab(d, t).click(); sa.wait_for_timeout(400)
                if {t: _on(d, t) for t in want} != want:
                    d.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).click()
                    print(f"[{idx}] 체크가 원하는 대로 안 됨 — 취소"); continue
                d.locator("button:visible", has_text="반영하기").click(); sa.wait_for_timeout(4000)
                msg = [x.inner_text()[:30].replace("\n", " ") for x in sa.locator(DLG).all()]
                for b in sa.locator(DLG).locator("button:visible", has_text=re.compile(r"^\s*확인")).all():
                    b.click(); sa.wait_for_timeout(1500)
                q = w.query(sa, y, m)
                after = [k for k, v in w.diffs(w.pick(q[0], m)).items() if v[2]]
                print(f"[{idx}] {msg} | 전 차액 {before} → 뒤 차액 {after} 차액사원 {sum(str(e.get('yn_cha')) == '1' for e in q[1])}", flush=True)
            except Exception as e:
                print(f"[{idx}] 오류 {(str(e).splitlines() or [repr(e)])[0][:100]}")
            finally:
                sa.close()
            time.sleep(3)


# ---------- 4) PDF: 위하고 인쇄 창(WehagoPrint2.exe)을 마우스·키로 ----------
U = ctypes.WinDLL("user32")
U.WindowFromPoint.argtypes = [wintypes.POINT]; U.WindowFromPoint.restype = wintypes.HWND
U.GetForegroundWindow.restype = wintypes.HWND
U.SetProcessDPIAware()
PRINT_TITLE = "Duzon - PrintDialog"
# 창 왼쪽 위 기준 실제 픽셀 위치 (2026-12-21 1920x1080·창 1275x918 에서 잰 값)
P_PDF, P_FORM, P_FORM_SLIP, P_CLOSE, P_TITLE = (284, 252), (364, 408), (215, 602), (1255, 18), (600, 15)
P_EXPAND = (372, 330)   # '인쇄 설정' 칸 펼침 단추 (2026-12-23)


def _wins(title):
    out = []
    @ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    def cb(h, _):
        if U.IsWindowVisible(h):
            b = ctypes.create_unicode_buffer(256); U.GetWindowTextW(h, b, 256)
            if b.value == title:
                r = wintypes.RECT(); U.GetWindowRect(h, ctypes.byref(r))
                if r.right - r.left > 300: out.append((h, r.left, r.top, r.right - r.left))
        return True
    U.EnumWindows(cb, 0)
    return out


def _wait_win(title, sec=20, gone=False):
    for _ in range(sec * 4):
        ws = _wins(title)
        if (not ws) if gone else ws:
            return ws
        time.sleep(0.25)
    return None if not gone else _wins(title)


def _pid(h):
    d = wintypes.DWORD(); U.GetWindowThreadProcessId(wintypes.HWND(h), ctypes.byref(d)); return d.value


def _class_at(x, y):
    b = ctypes.create_unicode_buffer(64)
    U.GetClassNameW(wintypes.HWND(U.WindowFromPoint(wintypes.POINT(int(x), int(y)))), b, 64); return b.value


def _click(x, y):
    """인쇄 창 위만 클릭 — 다른 창이 가리면 인쇄 창을 앞으로, 그래도 가리면 멈춤 (2026-12-23 Claude 창이 가려 엉뚱한 곳을 누름)."""
    ws = _wins(PRINT_TITLE)
    assert ws, "인쇄 창이 없음"
    win = max(ws, key=lambda v: v[3]); h = wintypes.HWND(win[0])
    on_top = lambda: _pid(U.WindowFromPoint(wintypes.POINT(int(x), int(y)))) == _pid(win[0])
    if not on_top():
        U.SetForegroundWindow(h); time.sleep(0.5)
    if not on_top():
        U.ShowWindow(h, 6); time.sleep(0.7); U.ShowWindow(h, 9); time.sleep(1)   # 최소화→복원
        assert win in _wins(PRINT_TITLE), "인쇄 창 위치가 바뀜 — 클릭 안 함"
    assert on_top(), "다른 창이 인쇄 창을 가림 — 클릭 안 함"
    U.SetCursorPos(int(x), int(y)); time.sleep(0.15)
    U.mouse_event(2, 0, 0, 0, 0); U.mouse_event(4, 0, 0, 0, 0); time.sleep(0.3)


def _keys(*vks):   # 함께 누름 (예: 0x11 Ctrl + 0x41 A)
    for v in vks: U.keybd_event(v, 0, 0, 0)
    for v in reversed(vks): U.keybd_event(v, 0, 2, 0)
    time.sleep(0.3)


def _edit_texts(h):
    out = []
    @ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    def cb(ch, _):
        b = ctypes.create_unicode_buffer(64); U.GetClassNameW(ch, b, 64)
        if b.value == "Edit":
            n = U.SendMessageW(ch, 0x000E, 0, 0)   # WM_GETTEXTLENGTH
            t = ctypes.create_unicode_buffer(n + 1); U.SendMessageW(ch, 0x000D, n + 1, t)   # WM_GETTEXT
            out.append(t.value)
        return True
    U.EnumChildWindows(h, cb, 0)
    return out


def _clip(text):
    subprocess.run(["powershell", "-NoProfile", "-Command", "Set-Clipboard -Value $env:P"], env={**os.environ, "P": text}, check=True)
    got = subprocess.run(["powershell", "-NoProfile", "-Command", "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Get-Clipboard"],
                         capture_output=True, text=True, encoding="utf-8").stdout.strip()
    assert got == text, f"클립보드 다름: {got[-30:]}"   # 안 바뀌어 다른 회사 경로가 붙은 적 있음(2026-12-21)


def save_pdf(win, path):
    """인쇄 창의 PDF → 다른 이름으로 저장. 경로 칸을 읽어 맞을 때만 Enter."""
    _, x0, y0, _ = win
    _clip(path)
    for _ in range(3):   # 인쇄 창이 자료를 다 불러오기 전에는 PDF 버튼이 안 먹음
        _click(x0 + P_PDF[0], y0 + P_PDF[1])
        sv = _wait_win("다른 이름으로 저장", 8)
        if sv: break
    assert sv, "저장 창이 안 뜸"
    front = lambda: U.GetForegroundWindow() == sv[0][0]
    U.SetForegroundWindow(wintypes.HWND(sv[0][0])); time.sleep(0.4)
    assert front(), "저장 창이 앞이 아님 — 키 입력 안 함"
    _keys(0x11, 0x41); _keys(0x11, 0x56)   # Ctrl+A, Ctrl+V (파일 이름 칸에 포커스가 있음)
    time.sleep(0.5)
    if path not in _edit_texts(sv[0][0]):
        if front(): _keys(0x1B)   # Esc — 저장 창 취소 (위하고 화면이 아님)
        raise AssertionError("파일 이름 칸이 경로와 다름 — 저장 취소")
    assert front(), "저장 창이 앞이 아님 — Enter 안 누름"
    _keys(0x0D)
    for _ in range(60):
        if os.path.exists(path) and os.path.getsize(path) > 1000:
            break
        time.sleep(0.5)
    time.sleep(1.5)
    assert not _wins("다른 이름으로 저장 확인"), "덮어쓰기 확인 창 — 사람이 보기"


def pick_slip(win):
    """인쇄형태 → 급여명세서(근로기준1). '인쇄 설정' 칸이 접혀 있으면 펼친 뒤 고름."""
    at = lambda p: (win[1] + p[0], win[2] + p[1])
    _click(*at(P_FORM)); time.sleep(1.2)
    if _class_at(*at(P_FORM_SLIP)) != "ComboLBox":
        _click(*at(P_EXPAND)); time.sleep(1.2); _click(*at(P_FORM)); time.sleep(1.2)
    assert _class_at(*at(P_FORM_SLIP)) == "ComboLBox", "인쇄형태 목록이 안 열림"
    _click(*at(P_FORM_SLIP)); time.sleep(3)


def save_checked(win, path, title, name):
    """임시 이름으로 저장 → 검사 통과 때만 이전 파일과 바꿈. 실패하면 이전 파일은 그대로."""
    tmp = path[:-4] + "_새.pdf"
    if os.path.exists(tmp): os.remove(tmp)
    save_pdf(win, tmp)
    assert os.path.exists(tmp), "PDF 파일이 안 생김"
    ok = check_pdf(tmp, title, name)
    if ok[0]: os.replace(tmp, path)
    return ok


def check_pdf(path, title, name):
    with pdfplumber.open(path) as pdf:
        t = "".join((pg.extract_text() or "") for pg in pdf.pages).replace(" ", "")
        ok = title in t and norm(name)[:3] in norm(t)
        return ok, len(pdf.pages), f"{'가로' if pdf.pages[0].width > pdf.pages[0].height else '세로'}"


def open_print(c, main, biz, y, m):
    """급여자료입력 → 그 달 지급일(1건) → 조회 → '급여대장' 화면 → 인쇄 아이콘(스프라이트 0px -505px)."""
    sa, why = open_screen(c, main, biz, "")
    if not sa:
        return None, why
    d, rows = paydays(sa, y, m)
    if not d or len(rows) != 1:
        sa.close(); return None, f"지급일 {rows if not d else len(rows)}건 — 1건만 자동"
    d.get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
    if sa.get_by_text("작업년도 보다 이후의 년도입니다").count():   # 지급일이 다음 해일 때
        sa.locator("._isDialog:visible").get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
    sa.locator("button:visible", has_text=re.compile("^조회$")).last.click(); sa.wait_for_timeout(4000)
    if sa.locator("span.fakeinput:visible").first.inner_text().strip() != f"{y}.{m:02d}":
        sa.close(); return None, "귀속월 이상"
    sa.locator("button:visible", has_text=re.compile(r"^\s*급여대장\s*$")).first.click(); sa.wait_for_timeout(5000)
    ic = sa.evaluate("""() => [...document.querySelectorAll('button.WSC_LUXButton')].filter(b=>{const r=b.getBoundingClientRect();return r.top<90&&r.left>300&&r.width>0&&!b.innerText.trim()})
        .map(b=>{const r=b.getBoundingClientRect();return [Math.round(r.left),Math.round(r.top+r.height/2),(b.innerHTML.match(/(-?\\d+)px (-?\\d+)px/)||[''])[0]]})""")
    pr = [i for i in ic if i[2] == "0px -505px"]   # 옆 -44px 는 삭제 — 누르지 않음
    if len(pr) != 1:
        sa.close(); return None, f"인쇄 아이콘 {len(pr)}개"
    sa.mouse.click(pr[0][0] + 10, pr[0][1])
    return sa, rows[0]


def pdf_all(y, m, rows, redo):
    t0 = time.time()
    B = os.path.join(DESK, f"사회보험_{y}년{m}월"); S = os.path.join(DESK, f"{m}월분 급여명세서")
    os.makedirs(S, exist_ok=True)
    if _wins(PRINT_TITLE):
        raise SystemExit("인쇄 창이 이미 열려 있음 — 닫고 다시")
    print("※ 화면(마우스·키보드)을 곳마다 40초쯤 씁니다. 그동안 PC를 만지지 마세요.", flush=True)
    res = []
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = main_tab(c); close_smarta(c)
        for idx, name, biz in targets(rows):
            fs = [d for d in os.listdir(B) if os.path.isdir(os.path.join(B, d)) and norm(d) == norm(name)] if os.path.isdir(B) else []
            if len(fs) != 1:
                res.append((idx, f"사회보험 회사 폴더 {len(fs)}개 — 건너뜀")); print(res[-1]); continue
            f = fs[0]
            pa, ps = os.path.join(B, f, f"{f}_{m}월분 급여대장.pdf"), os.path.join(S, f"{f}_{m}월분 급여명세서.pdf")
            if os.path.exists(pa) and os.path.exists(ps) and not redo:
                res.append((idx, "이미 있음")); print(res[-1]); continue
            sa = None
            try:
                sa, info = open_print(c, main, biz, y, m)
                if not sa:
                    res.append((idx, info)); print(res[-1]); continue
                win = _wait_win(PRINT_TITLE, 25)
                assert win, "인쇄 창이 안 뜸"
                win = max(win, key=lambda v: v[3]); time.sleep(2)
                _click(win[1] + P_TITLE[0], win[2] + P_TITLE[1])
                ok1 = save_checked(win, pa, f"{y}년{m}월분급여대장", name)
                pick_slip(win)
                ok2 = save_checked(win, ps, f"{y}년{m}월분급여명세서", name)
                res.append((idx, f"대장 {ok1[1]}쪽 {ok1[2]} {'OK' if ok1[0] else '★제목/상호 다름'} | 명세 {ok2[1]}쪽(인원 {info.get('num')}) {ok2[2]} {'OK' if ok2[0] else '★제목/상호 다름'}"))
            except Exception as e:
                res.append((idx, "오류 " + (str(e).splitlines() or [repr(e)])[0][:100]))
            finally:
                win2 = _wins(PRINT_TITLE)
                if win2:
                    v = max(win2, key=lambda v: v[3]); _click(v[1] + P_CLOSE[0], v[2] + P_CLOSE[1]); _wait_win(PRINT_TITLE, 10, gone=True)
                if sa: sa.close()
            print(f"[{res[-1][0]}] {res[-1][1]}", flush=True)
            time.sleep(2)
    bad = [r for r in res if "OK" not in r[1] and r[1] != "이미 있음"]
    print(f"\n끝 {len(res)}곳, 확인 필요 {bad}\n[시간] {time.time() - t0:.0f}초")


def done_one(c, main, biz, y, m):
    """★쓰기: 급여자료입력 그 달 지급일(1건) 조회 → '완료' → "현재 입력하는 급여등을 완료하시겠습니까?" 확인 (PUT swsa0101/magam/ → yn_close 1)."""
    sa, why = open_screen(c, main, biz, "")
    if not sa:
        return why
    try:
        d, rows = paydays(sa, y, m)
        if not d or len(rows) != 1:
            return f"지급일 {rows if not d else len(rows)}건 — 1건만 자동"
        if str(rows[0].get("yn_close")) == "1":
            return "이미 완료"
        d.get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
        if sa.get_by_text("작업년도 보다 이후의 년도입니다").count():
            sa.locator("._isDialog:visible").get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
        sa.locator("button:visible", has_text=re.compile("^조회$")).last.click(); sa.wait_for_timeout(4000)
        if sa.locator("span.fakeinput:visible").first.inner_text().strip() != f"{y}.{m:02d}":
            return "귀속월 이상"
        sa.locator("button:visible", has_text=re.compile(r"^\s*완료\s*$")).first.click(); sa.wait_for_timeout(2000)
        dl = sa.locator(DLG + ", ._isDialog:visible").filter(has_text="완료하시겠습니까")
        if dl.count() != 1:
            return "완료 확인 창이 안 뜸 — 멈춤"
        with sa.expect_response(lambda r: "swsa0101/magam" in r.url, timeout=15000) as rp:
            dl.get_by_role("button", name=re.compile("^확인")).first.click()
        return None if rp.value.ok else f"magam 응답 {rp.value.status}"
    finally:
        sa.close()


def done_all(y, m, rows):
    """--done: 그 달 지급일 완료 → 탭 새로 열어 yn_close 1 재확인."""
    t0 = time.time(); res = []
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = main_tab(c); close_smarta(c)
        for idx, name, biz in targets(rows):
            try:
                why = done_one(c, main, biz, y, m); time.sleep(3)
                if why and why != "이미 완료":
                    res.append((idx, why))
                else:
                    pl = pay_list(c, main, biz, y, m)
                    ok = isinstance(pl, list) and len(pl) == 1 and str(pl[0].get("yn_close")) == "1"
                    res.append((idx, (why or "완료") + (" OK" if ok else f" ★재확인 실패 {pl}")))
            except SystemExit:
                raise
            except Exception as e:
                res.append((idx, "오류 " + (str(e).splitlines() or [repr(e)])[0][:100]))
            finally:
                close_smarta(c)
            print(f"[{res[-1][0]}] {res[-1][1]}", flush=True)
            time.sleep(2)
    bad = [r for r in res if not r[1].endswith("OK")]
    print(f"\n끝 {len(res)}곳, 확인 필요 {bad}\n[시간] {time.time() - t0:.0f}초")


def also_slip(y, m, rows):
    B = os.path.join(DESK, f"사회보험_{y}년{m}월"); S = os.path.join(DESK, f"{m}월분 급여명세서")
    for idx, name, _ in targets(rows):
        f = [d for d in os.listdir(B) if os.path.isdir(os.path.join(B, d)) and norm(d) == norm(name)][0]
        src = os.path.join(B, f, f"{f}_{m}월분 급여대장.pdf"); dst = os.path.join(S, os.path.basename(src))
        shutil.copy2(src, dst); print(idx, "복사", os.path.getsize(src) == os.path.getsize(dst))


# ---------- 6) 종이 출력 (명령 "급여대장 출력") ----------
PRINTER = "Samsung M263x_M284x Series"
PDF_PS = r"""
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$fs=@(Get-ChildItem $env:D -Filter *.png | Sort-Object Name | ForEach-Object FullName)
$d=New-Object Drawing.Printing.PrintDocument
$d.PrinterSettings.PrinterName=$env:PR; $d.DocumentName=$env:DOC
if (-not $d.PrinterSettings.IsValid) { throw 'no printer' }
$d.PrinterSettings.Copies=1; $d.PrintController=New-Object Drawing.Printing.StandardPrintController
if ($env:OUT) { $d.PrinterSettings.PrintToFile=$true; $d.PrinterSettings.PrintFileName=$env:OUT }
$a4=$d.PrinterSettings.PaperSizes | Where-Object { $_.Kind -eq 'A4' } | Select-Object -First 1
$script:i=0
$d.add_QueryPageSettings({ param($o,$e) $m=[Drawing.Image]::FromFile($fs[$script:i]); $e.PageSettings.Landscape=($m.Width -gt $m.Height); $m.Dispose(); if ($a4) { $e.PageSettings.PaperSize=$a4 } })
$d.add_PrintPage({ param($o,$e) $m=[Drawing.Image]::FromFile($fs[$script:i]); $v=$e.Graphics.VisibleClipBounds
  $k=[Math]::Min($v.Width/$m.Width,$v.Height/$m.Height); $w=$m.Width*$k; $h=$m.Height*$k
  $e.Graphics.DrawImage($m,[single](($v.Width-$w)/2),[single](($v.Height-$h)/2),[single]$w,[single]$h)
  $m.Dispose(); $script:i++; $e.HasMorePages=($script:i -lt $fs.Count) })
$d.Print()
if ($script:i -ne $fs.Count) { throw "printed $($script:i) of $($fs.Count)" }
'ok ' + $script:i
"""
XL_PS = r"""
$ErrorActionPreference='Stop'
$dev=Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices'; $def=(Get-CimInstance Win32_Printer -Filter 'Default=TRUE').Name
$x=New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
try {
  $wb=$x.Workbooks.Open($env:F,0,$true)
  # 한글 엑셀은 'Ne01:에 있는 이름' 형식만 받음. 'on' 형식이면 오류 없이 기본 프린터(ALPDF)로 감
  $x.ActivePrinter=$x.ActivePrinter.Replace($def,$env:PR).Replace(($dev.$def -replace '^winspool,',''),($dev.$env:PR -replace '^winspool,',''))
  if (-not $x.ActivePrinter.EndsWith($env:PR)) { throw "printer: $($x.ActivePrinter)" }
   $ws=$wb.Worksheets.Item(1); $u=$ws.UsedRange
  $ws.PageSetup.Zoom=$false; $ws.PageSetup.FitToPagesWide=1; $ws.PageSetup.FitToPagesTall=1
  $ws.PageSetup.Orientation= $(if ($u.Width -gt $u.Height) {2} else {1})
  if ($env:OUT) { $ws.PrintOut(1,1,1,$false,[Type]::Missing,$true,$true,$env:OUT) } else { $ws.PrintOut(1,1,1,$false) }
  'ok ' + $ws.PageSetup.Pages.Count
} finally { if ($wb) { $wb.Close($false) }; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
"""


def print_xlsx(path, printer=PRINTER, out=""):
    """첫 시트를 한 장(가로1·세로1)에 맞춰 1부. 원본은 읽기 전용으로 열고 저장 안 함. out 이 있으면 파일로(시험용)."""
    r = subprocess.run(["powershell", "-NoProfile", "-Command", XL_PS], env={**os.environ, "F": path, "PR": printer, "OUT": out},
                       capture_output=True, text=True, encoding="cp949", errors="replace", timeout=120)
    assert r.returncode == 0 and "ok" in r.stdout, (r.stderr or r.stdout).strip()[-150:]
    return r.stdout.strip()


def print_pdf(path, printer=PRINTER, out=""):
    """쪽마다 그림(300dpi)으로 바꿔 프린터로 바로 1부 — 화면·알PDF 안 씀. 방향은 쪽 크기로 자동, 잘리지 않게 맞춤."""
    with tempfile.TemporaryDirectory() as d:
        with pdfplumber.open(path) as pdf:
            land = pdf.pages[0].width > pdf.pages[0].height
            for i, p in enumerate(pdf.pages):
                p.to_image(resolution=300).original.save(os.path.join(d, f"{i:04}.png"))
            n = len(pdf.pages)
        r = subprocess.run(["powershell", "-NoProfile", "-Command", PDF_PS],
                           env={**os.environ, "D": d, "PR": printer, "OUT": out, "DOC": os.path.basename(path)},
                           capture_output=True, text=True, encoding="cp949", errors="replace", timeout=180)
    assert r.returncode == 0 and f"ok {n}" in r.stdout, (r.stderr or r.stdout).strip()[-150:]
    return f"{'가로' if land else '세로'} {n}쪽"


def print_all(y, m, rows, dry):
    """사회보험 회사 폴더 안 파일만(pdf·xlsx), 파일마다 1장. 건강 개인별=가로, 국민연금=세로, 급여대장=가로(PDF 쪽 크기로 자동)."""
    t0 = time.time(); B = os.path.join(DESK, f"사회보험_{y}년{m}월")
    jobs = []
    for idx, name, _ in targets(rows):
        fs = [d for d in os.listdir(B) if os.path.isdir(os.path.join(B, d)) and norm(d) == norm(name)]
        if len(fs) != 1:
            print(f"[{idx}] 회사 폴더 {len(fs)}개 — 건너뜀"); continue
        for fn in sorted(os.listdir(os.path.join(B, fs[0]))):
            if fn.lower().endswith((".pdf", ".xlsx")) and not fn.startswith("~$"):
                jobs.append((idx, os.path.join(B, fs[0], fn)))
    print(f"출력할 파일 {len(jobs)}개 (PDF {sum(j[1].lower().endswith('.pdf') for j in jobs)}, 엑셀 {sum(j[1].lower().endswith('.xlsx') for j in jobs)}) → {PRINTER}, 파일마다 1부")
    if dry:
        for i, f in jobs: print(f"  [{i}] {os.path.basename(f)}")
        return
    bad = []
    for idx, f in jobs:
        try:
            how = print_xlsx(f) if f.lower().endswith(".xlsx") else print_pdf(f)
            print(f"[{idx}] {os.path.basename(f)[:40]} → {how}", flush=True)
        except Exception as e:
            bad.append((idx, os.path.basename(f))); print(f"[{idx}] {os.path.basename(f)[:40]} 오류 {str(e)[:100]}", flush=True)
    print(f"\n끝 {len(jobs)}개, 실패 {bad}\n[시간] {time.time() - t0:.0f}초")


def selftest():
    assert not any(any(e in t[1] for e in EXCLUDE) for t in targets()), "제외 회사가 대상에 들어감"
    assert _wins("이런 제목의 창은 없음 12345") == []
    print("selftest 통과 — 대상", len(targets()), "곳")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("ym", nargs="?")
    ap.add_argument("rows", nargs="*", type=int)
    ap.add_argument("--copy", nargs="+", type=int)
    ap.add_argument("--reflect", nargs="+", type=int)
    ap.add_argument("--nps", action="store_true")
    ap.add_argument("--pdf", nargs="*", type=int)
    ap.add_argument("--redo", action="store_true")
    ap.add_argument("--also-slip", nargs="+", type=int)
    ap.add_argument("--done", nargs="*", type=int, help="★쓰기: 급여자료입력 그 달 지급일 '완료'")
    ap.add_argument("--print", nargs="*", type=int, dest="prt")
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--xl-test", help="엑셀 한 개를 Microsoft Print to PDF 로 (종이 없이 한 장 맞춤 시험)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        selftest(); sys.exit()
    if a.xl_test:
        o = os.path.join(os.environ["TEMP"], "xl_test.prn"); print("Excel 계산 쪽 수:", print_xlsx(a.xl_test, "Microsoft Print to PDF", o)); sys.exit()
    y, m = map(int, a.ym.split("-"))
    if a.copy: copy_prev(y, m, a.copy)
    elif a.reflect: reflect(y, m, a.reflect, a.nps)
    elif a.pdf is not None: pdf_all(y, m, a.pdf, a.redo)
    elif a.also_slip: also_slip(y, m, a.also_slip)
    elif a.done is not None: done_all(y, m, a.done)
    elif a.prt is not None: print_all(y, m, a.prt, a.dry)
    else: plan(y, m, a.rows)
