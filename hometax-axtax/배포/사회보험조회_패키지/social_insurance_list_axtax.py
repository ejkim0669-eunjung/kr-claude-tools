# -*- coding: utf-8 -*-
"""'사회보험 조회해줘' — 사회보험 조회명단 전체의 건강·국민연금·고용 자료를 한 폴더에 사업장별로 저장 + 점검.

사람: 9333 크롬에서 세 사이트 로그인만(건강보험 EDI·국민연금 EDI·고용산재 토탈). 그 뒤 자동.
  1) 로그인 확인 — 안 된 사이트는 탭을 열어 두고 그 사이트만 건너뜀(끝에 '로그인 필요'로 알림)
  2) 건강 nhis_edi_list → 연금 nps_edi_list → 고용 comwel_gy_list (한 사이트씩, 이미 받은 곳은 건너뜀)
  3) 근로자 없는 고용 지원금 엑셀은 휴지통으로(사용자 지정 2026-12-21)
  4) 점검: 사업장별 파일 유무 + 건강 PDF 통보년월 · 연금 PDF 결정월 · 지원금 엑셀 부과년월 → 폴더에 _점검표.xlsx
사용: python -I social_insurance_list_axtax.py 2026-12 [--only nhis,nps,gy] [--redo] [--check]
  --check : 사이트는 건드리지 않고 4) 점검만
저장: 바탕화면\\사회보험_YYYY년M월\\<명단 상호>\\  (산재는 받지 않음 — 사용자 지정)
"""
import os, re, sys, glob, time, argparse, subprocess, warnings, urllib.request, json
sys.stdout.reconfigure(encoding="utf-8")
warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import openpyxl, pdfplumber

CDP = "http://127.0.0.1:9333"
LIST = os.path.join(HERE, "사회보험 조회명단.xlsx")
EXCLUDE = ("플레이모도",)
SITES = {  # 이름: (스크립트, 탭 주소에 들어가는 글자, 새 탭 주소)
    "nhis": ("nhis_edi_list_axtax.py", "edi.nhis.or.kr", "https://edi.nhis.or.kr/homeapp/wep/m/retrieveMain.xx"),
    "nps": ("nps_edi_list_axtax.py", "edi.nps.or.kr", "https://edi.nps.or.kr/"),
    "gy": ("comwel_gy_list_axtax.py", "comwel.or.kr", "https://total.comwel.or.kr/"),
}
LABEL = {"nhis": "건강보험", "nps": "국민연금", "gy": "고용보험"}


def site_ready(name):
    """로그인 여부 — 머리말 글자 하나로 단정하지 않고 작업 화면 요소를 같이 본다(CLAUDE.md). 고용은 조회 화면까지 연다."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        ctx = pw.chromium.connect_over_cdp(CDP).contexts[0]
        pages = [p for p in ctx.pages if SITES[name][1] in p.url]
        if not pages:
            urllib.request.urlopen(urllib.request.Request(CDP + "/json/new?" + SITES[name][2], method="PUT"), timeout=5)
            return False, "탭 없음 — 새로 열어 둠, 로그인 필요"
        for _ in range(2):  # 한 번 읽고 단정하지 않는다
            try:
                if name == "nhis":
                    p = next((x for x in pages if "retrieveMain" in x.url), None)
                    if p and not p.locator("input[type=password]").count() and p.locator("#tbwepz01VO").count():
                        return True, ""
                elif name == "nps":
                    import nps_edi_axtax as m
                    p = m.get_nps(ctx)
                    if p and not m.is_login_page(p) and p.evaluate("() => !!JSON.parse(localStorage.getItem('gdsUser')||'{}').bplcMngNo"):
                        return True, ""
                else:
                    p = pages[0]
                    has = lambda: p.evaluate("() => !!document.getElementById('mf_wfm_content_maeGwanriNo') && !!document.getElementById('mf_wfm_content_btnSearch')")
                    if has():
                        return True, ""
                    if "로그아웃" in p.inner_text("body"):  # 로그인돼 있으면 '자주 찾는 서비스'로 조회 화면을 연다
                        q = p.locator("#mf_wfm_content_gen_firstGenerator_1_quickMenu")
                        if not q.count():
                            p.goto(SITES[name][2]); p.wait_for_timeout(4000)
                        if q.count():
                            q.first.click(force=True)
                            for _ in range(15):
                                p.wait_for_timeout(1000)
                                if has():
                                    return True, ""
            except Exception:
                pass
            time.sleep(3)
        return False, "로그인 화면 또는 작업 화면 아님 — 로그인 필요"


def run_site(name, ym, extra, log):
    t0 = time.time()
    cmd = [sys.executable, "-I", "-u", os.path.join(HERE, SITES[name][0]), ym] + extra
    keep = re.compile(r"^\[명단|^\[\d+/\d+\]|저장|실패|없음|불일치|건너뜀|≠|ERROR|오류|로그인|완료|\[요약\]")
    with open(log, "a", encoding="utf-8") as lf:
        lf.write(f"\n===== {LABEL[name]} {' '.join(cmd[2:])}\n")
        pr = subprocess.Popen(cmd, cwd=HERE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")
        for line in pr.stdout:
            lf.write(line)
            if keep.search(line) and "SyntaxWarning" not in line:
                print("  " + line.rstrip(), flush=True)
        pr.wait()
    return int(time.time() - t0), pr.returncode


def trash_empty_subsidy(base):
    """근로자명이 하나도 없는 고용 지원금 엑셀 → 휴지통(되살릴 수 있게)."""
    empty = []
    for f in glob.glob(os.path.join(base, "*", "사회보험료지원금*.xlsx")):
        rows = list(openpyxl.load_workbook(f, data_only=True).active.iter_rows(values_only=True))
        if not rows or "근로자명" not in rows[0]:
            continue
        i = list(rows[0]).index("근로자명")
        if not any(r[i] not in (None, "") for r in rows[1:]):
            empty.append(f)
    for f in empty:
        ps = ("Add-Type -AssemblyName Microsoft.VisualBasic; [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile("
              f"'{f.replace(chr(39), chr(39) * 2)}','OnlyErrorDialogs','SendToRecycleBin')")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=False)
    return len(empty)


def pdf_text(f):
    with pdfplumber.open(f) as p:
        return re.sub(r"\s", "", "".join(x.extract_text() or "" for x in p.pages[:1]))


def check(base, ym):
    """사업장별 파일 유무와 달 재검사 → _점검표.xlsx. 돌려주는 값: (사업장 수, 문제 줄 목록)."""
    y, mth = ym[:4], int(ym[5:])
    names = []
    for i, r in enumerate(openpyxl.load_workbook(LIST, data_only=True).active.iter_rows(min_row=2, values_only=True), 1):
        if r[1] and not any(x in str(r[1]) for x in EXCLUDE):
            names.append((i, str(r[1]).strip()))
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "점검"
    ws.append(["명단", "상호", "건강 고지내역서", "연금 결정내역", "연금 국고지원", "고용 당월보험료", "고용 지원금", "메모"])
    bad = []
    for i, n in names:
        d = os.path.join(base, re.sub(r'[\\/:*?"<>|]', "_", n))
        fs = os.listdir(d) if os.path.isdir(d) else []
        memo = []
        h = [f for f in fs if f.startswith("건강보험개인별내역")]
        if h and f"통보년월{y}년{mth}월" not in pdf_text(os.path.join(d, h[0])):
            memo.append("건강 PDF 달 불일치")
        p = [f for f in fs if "2차최종결정" in f]
        if p and not re.search(rf"{y}[-.년]?{mth:02d}", pdf_text(os.path.join(d, p[0]))):
            memo.append("연금 PDF 달 불일치")
        for f in [f for f in fs if f.startswith("사회보험료지원금")]:
            rows = list(openpyxl.load_workbook(os.path.join(d, f), data_only=True).active.iter_rows(values_only=True))
            if "부과년월" in rows[0]:
                k = list(rows[0]).index("부과년월")
                if any(r[k] and r[k] != f"{y}-{mth:02d}" for r in rows[1:]):
                    memo.append("지원금 부과년월 불일치")
        row = [i, n, "O" if h else "", "O" if p else "", sum("국고지원" in f for f in fs) or "",
               "O" if any(f.startswith("당월보험료") for f in fs) else "",
               "O" if any(f.startswith("사회보험료지원금") for f in fs) else "", ", ".join(memo)]
        ws.append(row)
        if memo or not (h and p and row[5]):
            bad.append(f"명단 {i}번: " + ", ".join(memo + [k for k, v in (("건강 없음", h), ("연금 없음", p), ("고용 없음", row[5])) if not v]))
    for c, w in zip("ABCDEFGH", (6, 30, 14, 14, 12, 14, 12, 30)):
        ws.column_dimensions[c].width = w
    wb.save(os.path.join(base, "_점검표.xlsx"))
    return len(names), bad


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym")
    ap.add_argument("--only", default="nhis,nps,gy")
    ap.add_argument("--redo", action="store_true")
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args()
    assert re.fullmatch(r"\d{4}-\d{2}", a.ym), "YYYY-MM"
    base = os.path.join(os.path.join(os.path.expanduser("~"), "Desktop"), f"사회보험_{a.ym[:4]}년{int(a.ym[5:])}월")
    log = os.path.join(HERE, "logs", f"사회보험_{a.ym.replace('-', '')}.log")
    os.makedirs(os.path.dirname(log), exist_ok=True)
    T0, times, need_login = time.time(), {}, []
    if not a.check:
        for s in [x for x in a.only.split(",") if x in SITES]:
            ok, why = site_ready(s)
            if not ok:
                print(f"[{LABEL[s]}] {why} — 건너뜀", flush=True); need_login.append(LABEL[s]); continue
            print(f"\n[{LABEL[s]}] 시작", flush=True)
            extra = ["--redo"] if a.redo else []
            times[LABEL[s]], rc = run_site(s, a.ym, extra, log)
            if rc:
                print(f"[{LABEL[s]}] 끝 코드 {rc} — 로그 {log}")
        if os.path.isdir(base):
            print(f"\n[정리] 근로자 없는 고용 지원금 엑셀 {trash_empty_subsidy(base)}개 휴지통으로")
    if not os.path.isdir(base):
        raise SystemExit(f"폴더 없음: {base}")
    t1 = time.time()
    n, bad = check(base, a.ym)
    times["점검"] = int(time.time() - t1)
    print(f"\n[점검] 명단 {n}곳(플레이모도 제외) · 문제/빠짐 {len(bad)}줄 → {os.path.join(base, '_점검표.xlsx')}")
    for b in bad:
        print("  " + b)
    if need_login:
        print(f"[로그인 필요] {', '.join(need_login)} — 로그인 뒤 같은 명령을 다시 하면 받은 곳은 건너뜀")
    print(f"[시간] 전체 {int(time.time() - T0)}초 · " + " · ".join(f"{k} {v}초" for k, v in times.items()))
    print(f"[로그] {log}")


if __name__ == "__main__":
    main()
