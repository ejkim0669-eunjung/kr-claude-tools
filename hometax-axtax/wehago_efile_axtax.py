"""위하고 전자신고 파일제작 5종 — 원천징수·지방소득세·근로간이·사업간이·기타간이 (화면지도 섹션 20)
대상: '2026귀속 연말정산 및 지급명세서.xlsx' 시트 거래처 (+ EXTRA 지점). 화면 목록에서 체크만 하고 '제작(F4)'.

  python -I wehago_efile_axtax.py --month 2026-11 --half 2 --dry      ← 조회·체크·누락검사만 (제작 안 함)
  python -I wehago_efile_axtax.py --month 2026-11 --half 2             ← 실제 제작 (서식마다 비밀번호는 사람이 입력)
  --forms 원천 지방 근로 사업 기타   (일부만)

--month: 원천·지방 = 지급년월, 사업·기타 = 제출대상 월.  --half: 근로간이 1=상반기 2=하반기.
안전: 파일 비밀번호 칸은 읽지도 입력하지도 않는다. 창이 뜨면 멈추고 사람이 입력 → '전자신고 파일 제작(Enter)' 누를 때까지 기다린다.
파일은 위하고가 바탕화면에 저장한다(시연: 바탕화면\\20261204C103900.01 모양).
"""
import argparse, re, sys, time, winsound
from datetime import datetime
from pathlib import Path
import openpyxl
from playwright.sync_api import sync_playwright

MENU = "https://smarta.wehago.com/#/smarta/humanresource?wehagoT&cNum=4383813&taxNum=1080625&taxAccounts=8&taxDate=2026010120261231&yn_private=0"
SHEETS = r"C:\Users\admin\Desktop\1. 김은정 거래처\4.연말정산\2026년 귀속 연말정산\2026귀속 연말정산 및 지급명세서.xlsx"
BOOK = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
DESK = Path(r"C:\Users\admin\Desktop")
OUT = Path(__file__).parent / "debug_explore" / "전자신고"
NOT_FIRM = {"양식", "Sheet13"}          # 회사가 아닌 시트
EXTRA = ["플레이모도클럽"]               # 시트는 본점이지만 지점 줄도 체크 (사용자 지정 2026-12-04)
# 서식 → (화면ID, 간이 '구분' 목록 글자)
FORMS = {"원천": ("SWER0101", None), "지방": ("SWER0109", None),
         "근로": ("SWHM0105", "1. 근로소득(SC)"), "사업": ("SWHM0105", "2. 거주자 사업소득(SF)"),
         "기타": ("SWHM0105", "4. 거주자의 기타소득(SE)")}
PW_JS = """() => [...document.querySelectorAll('input[type=password], span.fakeinput')]
  .some(e => e.offsetParent !== null && (e.tagName === 'INPUT' || (e.innerText || '').includes('비밀번호')))"""


def norm(s): return re.sub(r"\([^)]*\)|주식회사|유한회사|재단법인|사단법인|\s|㈜", "", str(s or ""))
def digits(s): return re.sub(r"\D", "", str(s or ""))


def load_lists():
    names = [n for n in openpyxl.load_workbook(SHEETS, read_only=True).sheetnames if n not in NOT_FIRM]
    ws = openpyxl.load_workbook(BOOK, data_only=True, read_only=True).active
    book = [(norm(r[2]), digits(r[3])) for r in ws.iter_rows(min_row=2, values_only=True) if len(digits(r[3])) == 10]
    return names, book


def biz_of(sh, book):  # 담당거래처 명단의 사업자번호 (정확히 → 포함, 하나일 때만)
    hit = [b for n, b in book if n == sh] or [b for n, b in book if n and (sh in n or n in sh)]
    return hit[0] if len(set(hit)) == 1 else None


def match(rows, names, book):
    """rows=[(상호, 사업자번호|'')] → (체크할 줄 번호, 보고 줄들). 번호 → 상호 정확 → 포함 후보 하나."""
    G, BZ = [norm(n) for n, _ in rows], [digits(b) for _, b in rows]
    has_biz = any(BZ)
    want, notes = set(), []
    for k, name in enumerate(names, 1):
        sh, biz = norm(name), biz_of(norm(name), book)
        hit = [i for i, b in enumerate(BZ) if has_biz and biz and b == biz]
        tag = "번호"
        if not hit and not (has_biz and biz):  # 번호로 가릴 수 없을 때만 이름으로
            hit, tag = [i for i, g in enumerate(G) if g == sh], "이름"
            if not hit:
                c = [i for i, g in enumerate(G) if len(sh) >= 2 and len(g) >= 2 and (sh in g or g in sh)]
                hit, tag = (c, "포함") if len(c) == 1 else ([], f"후보{len(c)}")
        if hit:
            want |= set(hit)
            if tag == "포함": notes.append(f"  포함으로 맞춤 시트{k} (눈으로 확인)")
        else:  # 누락 검사: 번호·앞3글자로 다시 찾는다
            near = sum(1 for g in G if sh[:3] and sh[:3] in g)
            star = "★번호가 화면에 있음" if (has_biz and biz and biz in BZ) else ""
            notes.append(f"  체크안됨 시트{k}: 사유={tag} 명단번호={'있음' if biz else '없음'} 앞3글자비슷={near} {star}")
    for ex in EXTRA:
        add = {i for i, g in enumerate(G) if ex in g} - want
        if add: notes.append(f"  EXTRA '{ex}' 지점 줄 {len(add)}곳 추가 체크")
        want |= add
    return sorted(want), notes


def close_notice(sa):  # 간이 화면 첫 안내창 ('다음부터 이 창을 띄우지 않음'은 안 누름)
    for _ in range(3):
        b = sa.locator("button.SAOverConfirm:visible", has_text=re.compile(r"^확인$"))
        if b.count() == 0: return
        b.first.click(); sa.wait_for_timeout(800)


def pick(sa, current_re, option):  # LUX 목록: 지금 값 칸을 눌러 열고 a 글자로 고름
    if sa.locator("span.fakeinput:visible", has_text=option).count():
        return  # 이미 그 값
    # 칸 글자가 아니라 바로 위 부모의 div.fakebutton('리스트 열기')을 눌러야 목록이 열린다
    sa.locator("span.fakeinput:visible", has_text=current_re).first.locator("xpath=..").locator("div.fakebutton").first.click()
    sa.wait_for_timeout(700)
    sa.locator("a:visible", has_text=option).first.click(); sa.wait_for_timeout(1000)
    if sa.locator("span.fakeinput:visible", has_text=option).count() == 0:
        raise RuntimeError(f"목록에서 '{option}' 고르기 실패")


def open_screen(sa, sid):
    sa.goto(MENU); sa.wait_for_timeout(4000)
    if sa.evaluate(PW_JS): raise SystemExit("로그인/비밀번호 화면 — 사람이 처리하세요")
    sa.locator("a#menu_3").click(); sa.wait_for_timeout(1500)
    sa.locator(f"a#{sid}.text_link").click(); sa.wait_for_timeout(5000)
    close_notice(sa)


def query(sa, sid, form, ym, half):
    """조건을 넣고 조회. 조회 요청 주소에 기간 글자가 있는지로 기간을 증명한다."""
    y, m = ym.split("-")
    urls = []
    sa.on("request", lambda r: urls.append(r.url) if r.method == "GET" and f"/smarta/{sid.lower()}/" in r.url else None)
    if sid != "SWHM0105":
        # 열면 첫 월 칸에 초점 → 월·Enter·월·Enter 후 구분·담당자·수임처 Enter 로 조회 (수임처 빈 칸 = 전체)
        for k in [m, "Enter", m, "Enter", "Enter", "Enter", "Enter"]:
            sa.keyboard.press("Enter") if k == "Enter" else sa.keyboard.type(k)
            sa.wait_for_timeout(700)
        want = f"{y}{m}"
    else:
        pick(sa, re.compile(r"^\d+\. .*\((SC|SF|SE|SI|SH)\)"), FORMS[form][1])
        if form == "근로":
            pick(sa, re.compile(r"반기"), "1. 상반기" if half == 1 else "2. 하반기")
        else:
            pick(sa, re.compile(r"^\d+\. (\d+월|.*반기)"), f"{int(m)}. {int(m)}월")
        # 사람 시연: 담당자 칸을 누르고 Enter 두 번 → 조회 (수임처 빈 칸 = 전체; 회사 코드도움에서 전부 고르면 406 오류)
        sa.locator("span.fakeinput:visible", has_text="0. 전체").first.click(); sa.wait_for_timeout(500)
        sa.keyboard.press("Enter"); sa.wait_for_timeout(500); sa.keyboard.press("Enter")
        want = None
    # 요청이 멈출 때까지 (원천은 회사마다 요청이 수백 번 감)
    last, t0 = -1, time.time()
    while time.time() - t0 < 180:
        sa.wait_for_timeout(2000)
        loading = "불러오고 있습니다" in sa.evaluate("() => document.body.innerText")
        if not loading and len(urls) == last and (urls or time.time() - t0 > 12): break
        last = len(urls)
    else:
        raise RuntimeError("3분 넘게 조회가 안 끝남")
    if "Not Acceptable" in sa.evaluate("() => document.body.innerText"):
        raise RuntimeError("조회 오류 406 Not Acceptable")
    if want and not any(want in u for u in urls):
        raise RuntimeError(f"조회 요청에 기간 {want} 이 안 보임 — 기간 입력 실패로 보고 멈춤")
    return urls[:1]


def read_rows(sa):
    return sa.evaluate("""() => { const g = Grids.getActiveGrid(); if (!g) return null;
      const d = g.getDataProvider(), f = d.getFields().map(x => x.fieldName);
      return [...Array(d.getRowCount()).keys()].map(i => [d.getValue(i, 'NM_KRCOM'), f.includes('NO_BIZ') ? d.getValue(i, 'NO_BIZ') : '', d.getValue(i, 'YN_EXCEPT')]); }""")


def check_rows(sa, want):
    r = sa.evaluate("""(want) => { const g = Grids.getActiveGrid(), d = g.getDataProvider(), W = new Set(want);
      for (let r = 0; r < d.getRowCount(); r++) { const it = g.getItemIndex(r), need = W.has(r);
        if (g.isCheckedRow(it) !== need) g.checkRow(it, need, false, true); }
      const ck = g.getCheckedRows().map(i => g.getDataRow(i)).sort((a, b) => a - b);
      return {n: ck.length, same: ck.join() === [...W].sort((a, b) => a - b).join()}; }""", want)
    sa.wait_for_timeout(800)
    foot = [t for t in sa.evaluate("() => document.body.innerText").split("\n") if "선택한 회사" in t]
    return r, (foot[0] if foot else "")


def make(sa, log):
    """제작(F4) → 비밀번호 창에서 사람을 기다림 → 창이 닫히면 바탕화면 새 파일 확인."""
    t0 = time.time()
    sa.locator("button:visible", has_text="제작(F4)").last.click()
    for _ in range(20):
        sa.wait_for_timeout(500)
        if sa.evaluate(PW_JS): break
    else:
        msg = " | ".join(t for t in sa.evaluate("() => document.body.innerText").split("\n") if t.strip())[-200:]
        raise RuntimeError(f"비밀번호 창이 안 뜸 — 화면 끝 글자: {msg}")
    log("  ▶ 비밀번호 창이 떴습니다. 사람이 비밀번호를 넣고 '전자신고 파일 제작(Enter)'을 눌러 주세요. (최대 10분 기다림)")
    winsound.MessageBeep()
    while sa.evaluate(PW_JS):  # 값은 읽지 않고 창이 사라질 때까지만 본다
        if time.time() - t0 > 600: raise RuntimeError("10분 안에 제작이 안 됨")
        sa.wait_for_timeout(1000)
    for _ in range(30):   # 파일이 창 닫힌 뒤 몇 초 늦게 생김(일용 SWER0106 2026-12-11, 5초로는 못 봄)
        sa.wait_for_timeout(1000)
        new = [p.name for p in DESK.iterdir() if p.is_file() and p.stat().st_mtime > t0 and not p.name.startswith("~$")
               and not p.suffix.lower().startswith(".xls")]
        if new:
            break
    return new


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", required=True, help="YYYY-MM (원천·지방 지급월, 사업·기타 제출월)")
    ap.add_argument("--half", type=int, choices=[1, 2], help="근로간이 1=상반기 2=하반기")
    ap.add_argument("--forms", nargs="+", default=list(FORMS), choices=list(FORMS))
    ap.add_argument("--dry", action="store_true", help="조회·체크·누락검사만, 제작 안 함")
    ap.add_argument("--firms", nargs="+", help="시트 명단 대신 이 상호들만 (명단에 없는 회사 한 건 신고용)")
    a = ap.parse_args()
    if not re.fullmatch(r"\d{4}-\d{2}", a.month): ap.error("--month 는 YYYY-MM")
    if "근로" in a.forms and not a.half: ap.error("근로간이는 --half 1 또는 2 가 필요")
    names, book = load_lists()
    if a.firms:
        names = a.firms
        EXTRA.clear()  # 시트용 지점 추가 체크는 --firms 때 안 함
    out = OUT / datetime.now().strftime("%Y%m%d_%H%M%S"); out.mkdir(parents=True)
    fh = (out / "결과.txt").open("w", encoding="utf-8")
    def log(s):
        print(s, flush=True); fh.write(s + "\n"); fh.flush()
    log(f"전자신고 파일제작 {'(dry)' if a.dry else '(실제)'} month={a.month} half={a.half} forms={a.forms} 시트회사={len(names)}")
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        sa = ctx.new_page()
        try:
            for form in a.forms:
                sid = FORMS[form][0]
                log(f"[{form}] {sid}")
                try:
                    open_screen(sa, sid)
                    query(sa, sid, form, a.month, a.half)
                    rows = read_rows(sa)
                    if rows is None: raise RuntimeError("그리드를 못 찾음")
                    want, notes = match([(n, b) for n, b, _ in rows], names, book)
                    r, foot = check_rows(sa, want)
                    exc = sum(1 for i in want if str(rows[i][2]) == "1")
                    log(f"  화면 {len(rows)}곳 / 체크 {r['n']}곳 (맞춘 결과와 같음={r['same']}) / 제작제외 표시 {exc}곳 / {foot}")
                    for s in notes: log(s)
                    sa.screenshot(path=str(out / f"{form}_체크.png"))
                    if not r["same"]: raise RuntimeError("체크 결과가 맞춘 결과와 다름 — 멈춤")
                    if a.dry or not want: continue
                    files = make(sa, log)
                    log(f"  제작 끝 — 바탕화면 새 파일: {files or '못 찾음(저장 위치 확인 필요)'}")
                    sa.screenshot(path=str(out / f"{form}_제작후.png"))
                except SystemExit:
                    raise
                except Exception as e:
                    log(f"  ✗ {form} 실패: {e}")
                    try: sa.screenshot(path=str(out / f"{form}_실패.png"))
                    except Exception: pass
                time.sleep(3)
        finally:
            sa.close()
    log(f"끝 → {out}")


if __name__ == "__main__":
    main()
