"""여러 스크립트에 같은 모양으로 복사돼 있던 부품을 한 곳에 모은 공용 모듈 (2026-12-12).

★새 스크립트만 이걸 import 한다. 화면에서 검증된 기존 스크립트는 그대로 둔다
  (함수 이름은 같아도 세부가 조금씩 달라 바꾸면 조용히 틀린 값이 날 수 있음 — 사용자 결정 2026-12-04).
쓰는 법 (`python -I` 는 스크립트 폴더를 경로에 안 넣으므로 먼저):
    import os, sys; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from axtax_common import CDP, is_login, wehago_main, open_smarta, rest, num, Laps, excel_batch
점검: python -I axtax_common.py --selftest
"""
import os, re, sys, time, random, tempfile, subprocess, urllib.request
from contextlib import contextmanager

CDP = "http://127.0.0.1:9333"            # localhost 로 쓰면 못 붙음
WORK = os.path.dirname(os.path.abspath(__file__))
DESKTOP = os.path.join(os.environ.get("USERPROFILE", r"C:\Users\admin"), "Desktop")
CHROME_EXE = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
CHROME_PROFILE = os.path.join(WORK, "chrome-profile")
# 위하고 메인 회사 검색칸. 끝 문구가 '대표자명'→'태그'로 바뀐 적 있어(2026-12-15) 앞부분만 맞춘다.
SEARCH_PH = re.compile(r"^회사명, 사업자등록번호")


class Fail(Exception):
    pass


def is_login(pg):
    """로그인 화면이면 True. 비밀번호 칸은 있는지만 보고 값은 절대 읽지 않는다."""
    return pg.locator("input[type=password]").count() > 0


def rest(a=2.0, b=5.0):
    """연속 조회 사이 2~5초 (국세청·공단 사이트 보호)."""
    time.sleep(random.uniform(a, b))


def num(v):
    """'1,234' / 1234.0 / None → 숫자. 정수면 int. 못 읽으면 Fail (조용히 0 으로 만들지 않음)."""
    if v in (None, ""):
        return 0
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = str(v).replace(",", "").replace("원", "").strip()
        if not s:
            return 0
        try:
            f = float(s)
        except ValueError:
            raise Fail(f"숫자 아님: {v!r}")
    return int(f) if f.is_integer() else f


class Laps:
    """끝에 찍는 [시간] 줄: t = Laps(); ...; t.lap('조회'); ...; print(t)"""
    def __init__(self):
        self.t0 = self.t = time.time()
        self.laps = []

    def lap(self, name):
        now = time.time()
        self.laps.append((name, round(now - self.t, 1)))
        self.t = now

    def __str__(self):
        return "[시간] " + " · ".join(f"{n} {s}초" for n, s in self.laps) + f" · 전체 {round(time.time() - self.t0, 1)}초"


# ── 크롬 9333 ─────────────────────────────────────────
def chrome_ready():
    try:
        with urllib.request.urlopen(CDP + "/json/version", timeout=3) as r:
            return r.status == 200
    except Exception:
        return False


def ensure_chrome(url="https://hometax.go.kr/"):
    """9333 크롬이 없으면 띄운다. 디버깅 포트 없는 크롬이 떠 있으면 멈추고 사람에게."""
    if chrome_ready():
        return
    r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq chrome.exe", "/NH"], capture_output=True, text=True)
    if "chrome.exe" in r.stdout:
        raise Fail("크롬이 떠 있지만 9333 포트가 없습니다 — 크롬 창을 모두 닫고 크롬띄우기.bat 로 다시 띄워 주세요.")
    subprocess.Popen([CHROME_EXE, "--remote-debugging-port=9333", f"--user-data-dir={CHROME_PROFILE}",
                      "--disable-features=LocalNetworkAccessChecks", "--new-window", url])
    for _ in range(30):
        time.sleep(2)
        if chrome_ready():
            return
    raise Fail("크롬을 띄웠지만 60초 안에 9333 에 붙지 못했습니다.")


# ── 위하고 ───────────────────────────────────────────
def wehago_main(ctx):
    """위하고 메인 탭 — 정확히 1개가 아니면 멈춤."""
    mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1:
        raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
    if is_login(mains[0]):
        raise SystemExit("위하고 로그인 화면 — 사람이 로그인한 뒤 다시")
    mains[0].bring_to_front()
    return mains[0]


@contextmanager
def open_smarta(ctx, main, biz, quick="회계", wait_ms=6000):
    """메인 검색칸에 사업자번호 → 퀵 버튼('회계'/'급여'/'인사') → SmartA 새 탭. 끝나면 반드시 닫음.
    버튼이 1개가 아니면 Fail (같은 번호 회사 여럿은 autoslip_send pick_quick 참고)."""
    box = main.get_by_placeholder(SEARCH_PH)
    box.fill(biz)
    box.press("Enter")
    main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text=quick)
    if btn.count() != 1:
        raise Fail(f"'{quick}' 버튼 {btn.count()}개")
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded")
        sa.wait_for_timeout(wait_ms)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        yield sa
    finally:
        sa.close()


# ── 엑셀 COM ─────────────────────────────────────────
def excel_batch(jobs):
    """엑셀을 한 번만 띄워 여러 일. jobs = [(src, dst, fmt)] (51=.xlsx, 56=.xls) 또는 [(src, None, '프린터')].
    파일마다 엑셀을 띄우면 한 번에 3~4초씩 더 든다."""
    if not jobs:
        return
    q = lambda v: "'" + str(v).replace("'", "''") + "'"
    lines = ["$ErrorActionPreference='Stop'", "$x=New-Object -ComObject Excel.Application", "$x.DisplayAlerts=$false", "try{"]
    for src, dst, how in jobs:
        lines.append(f"$w=$x.Workbooks.Open({q(src)},0,$true)")
        if dst:
            lines.append(f"$w.SaveAs({q(dst)},{how})")
        else:
            lines.append(f"$w.Worksheets(1).PrintOut([Type]::Missing,[Type]::Missing,1,$false,{q(how)})")
        lines.append("$w.Close($false)")
    lines.append("}finally{$x.Quit()}")
    fd, ps1 = tempfile.mkstemp(suffix=".ps1")
    os.close(fd)
    try:
        open(ps1, "w", encoding="utf-8-sig").write("\n".join(lines))   # BOM 없으면 한글 경로가 깨짐
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1],
                           capture_output=True, text=True, encoding="cp949", errors="replace", timeout=60 + 20 * len(jobs))
    finally:
        os.remove(ps1)
    bad = [os.path.basename(src) for src, dst, _ in jobs if dst and not os.path.exists(dst)]
    if bad or r.returncode:
        raise Fail(f"엑셀 작업 실패: {bad} {r.stderr.strip()[:300]}")


def selftest():
    assert num("1,234") == 1234 and num(1234.0) == 1234 and num("12.5") == 12.5
    assert num(None) == 0 and num("") == 0 and num("4,309,500원") == 4309500 and num(-3) == -3
    try:
        num("abc")
        raise AssertionError("abc 가 통과함")
    except Fail:
        pass
    t = Laps(); t.lap("a")
    assert str(t).startswith("[시간] a ")
    print("selftest 통과")


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest()
    else:
        print(__doc__)
