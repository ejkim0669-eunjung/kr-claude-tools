"""개인별노임내역.xls → 위하고 일용직급여일괄입력(SWSA0113) 엑셀서식 채우기 (+ --apply 로 업로드).

python -I wehago_daily_upload_axtax.py "개인별노임내역.xls"          # 서식 작성 + 재검사 (위하고 안 건드림)
python -I wehago_daily_upload_axtax.py "개인별노임내역.xls" --apply  # 위하고 기능 → 엑셀서식 불러오기 + 합계·사람별 대조 (쓰기)
python -I wehago_daily_upload_axtax.py "개인별노임내역.xls" --check  # 대조만 (읽기)
python -I wehago_daily_upload_axtax.py "개인별노임내역.xls" --close --print --efile
    --close: 입력 탭 '완료' → 지급명세서(제출집계표) 탭 '마감' (이미 되어 있으면 건너뜀, 마감합계=총합계 확인)
    --print: 지급명세서 탭 전체 체크 → 인쇄 → Duzon PrintDialog 창까지 (창의 '인쇄하기'는 화면으로 누름, 다른 모니터에 뜰 수 있음)
    --efile: 사무소 SmartA 일용직 전자신고(SWER0106)에서 수임처 칸에 이 회사만 넣어 조회(4초) → 체크 → 제작(F4) → 비밀번호는 사람
python -I wehago_daily_upload_axtax.py "개인별노임내역.xls" --slip        # 일반전표 말일 미지급비용(현장인건비) 한 줄 → 사람별 나누기 미리보기 (읽기)
python -I wehago_daily_upload_axtax.py "개인별노임내역.xls" --slip-apply  # 위 나누기 실제 (쓰기, 재조회 대조) — 9·10월과 같은 모양
python -I wehago_daily_upload_axtax.py --month 2026-11 --slip-apply [--firm 피티솔루션]  # "피티솔루션 일용직 분개": 원천\\M월 노임내역 자동, 이미 나눴으면 할 일 없음
끝에 [시간] 단계별 초, [개선점] 이번에 눈에 띈 것.

노임내역 한 사람 = 순번 줄 + 현장별 2줄씩 + '합 계' 2줄. 합계 줄로 금액, 현장 줄의 날짜칸으로 최종근무일.
  1줄째: T 일수, V 소득세, W 고용보험, X 건강보험, Z 이월건강, AA 기타공제, AB 공제합계, AC 실지급액
  2줄째: T 공수, U 노임총액, V 지방소득세, W 국민연금, X 요양보험, Y 이월국민연금, Z 이월요양
지급월 = 귀속월 = 노임년월 (위하고 2026-10 입력분이 같은 달로 확인, 2026-12-11).
서식 = 서식\\ilyongjig ilgwal_excel.xls (위하고 기능 → 엑셀서식 내려받기).
"""
import os, re, sys, subprocess, tempfile, time, importlib.util, shutil, atexit
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
TPL = os.path.join(HERE, "서식", "ilyongjig ilgwal_excel.xls")
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
CDP = "http://127.0.0.1:9333"
FIRM_DIR = os.path.join(DESK, "1. 김은정 거래처", "1.법인", "{y}년 법인자료", "{firm}", "원천", "{m}월")   # 노임내역 원본 = 그 달 원천 폴더 (10월분도 여기, 사용자 지시 2026-12-11)


def excel_convert(src, dst, fmt):
    """dohwa_payroll_upload 에서 복사 (51=xlsx, 56=xls)."""
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;$x.AutomationSecurity=3;"
          f"try{{$w=$x.Workbooks.Open('{src}',0,$true);$x.CalculateFull();$w.SaveAs('{dst}',{fmt});$w.Close($false)}}finally{{$x.Quit()}}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=180)
    if not os.path.exists(dst):
        sys.exit(f"엑셀 변환 실패: {os.path.basename(src)} {r.stderr.strip()[:200]}")


def n(v):
    return round(v) if isinstance(v, (int, float)) else 0


def num(v):
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0.0


def parse(path, tmp):
    x = os.path.join(tmp, "src.xlsx"); excel_convert(path, x, 51)
    ws = openpyxl.load_workbook(x, data_only=True).active
    firm = re.sub(r"^\(주\)|_개인별.*$", "", str(ws["A1"].value or "")).strip()
    v = lambda r, c: ws.cell(r, c).value
    people, cur, total = [], None, None
    for r in range(1, ws.max_row + 1):
        a = str(v(r, 1) or "").strip()
        m = re.search(r"성명:(.*?)\((\d{6}-\d{7})\)", a)
        if m:
            cur = {"name": m.group(1).strip(), "rrn": m.group(2), "ym": None, "last": 0, "row": r}
            people.append(cur)
        elif re.fullmatch(r"\d{4}\.\d{2}", a) and cur:      # 현장 줄 (2줄)
            if cur["ym"] not in (None, a):
                sys.exit(f"{r}행: 한 사람에 노임년월이 둘 — 멈춤")
            cur["ym"] = a
            for rr, cols in ((r, range(4, 19)), (r + 1, range(4, 20))):   # 1~15일 D:R, 16~31일 D:S
                for c in cols:
                    if num(v(rr, c)) > 0:   # 날짜칸은 글자 '1', '0.4'
                        cur["last"] = max(cur["last"], c - 3 + (15 if rr != r else 0))
        elif a == "합 계" and cur:
            cur.update(days=num(v(r, 20)), gongsu=num(v(r + 1, 20)), pay=n(v(r + 1, 21)), tax=n(v(r, 22)), local=n(v(r + 1, 22)),
                       emp=n(v(r, 23)), pen=n(v(r + 1, 23)), hea=n(v(r, 24)), care=n(v(r + 1, 24)),
                       carry=n(v(r + 1, 25)) + n(v(r, 26)) + n(v(r + 1, 26)) + n(v(r, 27)),
                       ded=n(v(r, 28)), net=n(v(r, 29)))
            cur = None
        elif a == "조회 총합계":
            total = dict(pay=n(v(r + 1, 21)), tax=n(v(r, 22)), local=n(v(r + 1, 22)), emp=n(v(r, 23)), pen=n(v(r + 1, 23)),
                         hea=n(v(r, 24)), care=n(v(r + 1, 24)), ded=n(v(r, 28)), net=n(v(r, 29)))
    return firm, people, total


KEYS = ("pay", "tax", "local", "emp", "pen", "hea", "care")


def check(people, total):
    bad = []
    for p in people:
        if "pay" not in p or not p["ym"]:
            bad.append(f"{p['row']}행: 합계 줄 없음"); continue
        if p["carry"]:
            bad.append(f"{p['row']}행: 이월·기타공제 있음 — 어디에 넣을지 사람이")
        if sum(p[k] for k in KEYS[1:]) + p["carry"] != p["ded"]:
            bad.append(f"{p['row']}행: 공제 합 ≠ 공제합계")
        if p["pay"] - p["ded"] != p["net"]:
            bad.append(f"{p['row']}행: 노임총액 − 공제 ≠ 실지급액")
        if not (1 <= p["last"] <= 31) or not p["days"]:
            bad.append(f"{p['row']}행: 최종근무일·일수 확인필요")
    if total is None:
        bad.append("조회 총합계 줄 없음")
    else:
        for k in total:
            if sum(p.get(k, 0) for p in people) != total[k]:
                bad.append(f"총합계 {k} 다름")
    if len({p["rrn"] for p in people}) != len(people):
        bad.append("같은 주민번호가 두 번 — 합칠지 사람이")
    return bad


def row_vals(p):
    ym = p["ym"].replace(".", "")
    foreign = "1" if p["rrn"][7] in "5678" else "0"
    return [p["name"], p["rrn"], ym, ym, int(p["days"]) if p["days"] == int(p["days"]) else p["days"], str(p["last"]), p["pay"], 0,
            p["emp"], p["pen"], p["hea"], p["care"], p["tax"], p["local"], None, None, None, foreign]


def build(people, out, tmp):
    t = os.path.join(tmp, "tpl.xlsx"); excel_convert(TPL, t, 51)
    wb = openpyxl.load_workbook(t); ws = wb.active
    if ws["A4"].value != "사원명" or ws["N4"].value != "지방소득세":
        sys.exit("서식 머리말이 예상과 다름 — 멈춤 (서식 다시 내려받기)")
    for i, p in enumerate(people):
        for c, val in enumerate(row_vals(p), 1):
            cell = ws.cell(5 + i, c, val)
            if isinstance(val, str):
                cell.number_format = "@"
    wx = os.path.join(tmp, "out.xlsx"); wb.save(wx)
    if os.path.exists(out):
        os.remove(out)
    excel_convert(wx, out, 56)


def recheck(people, out, tmp):
    b = os.path.join(tmp, "back.xlsx"); excel_convert(out, b, 51)
    ws = openpyxl.load_workbook(b, data_only=True).active
    bad = []
    for i, p in enumerate(people):
        got = [ws.cell(5 + i, c).value for c in range(1, 19)]
        want = row_vals(p)
        for c, (g, w) in enumerate(zip(got, want), 1):
            if (str(g).strip() if g is not None else None) != (str(w) if w is not None else None) and not (
                    isinstance(g, (int, float)) and isinstance(w, (int, float)) and g == w):
                bad.append(f"{5 + i}행 {c}열")
    if ws.cell(5 + len(people), 1).value:
        bad.append("서식에 남는 줄 있음")
    return bad


T, NOTES = [], []


def step(name, t0):
    T.append(f"{name} {time.perf_counter() - t0:.0f}초")


def recycle(path):
    """업로드·대조가 끝난 서식 파일은 휴지통으로 (사용자 지시 2026-12-11: 작업 때 만든 엑셀은 지움)."""
    ps = ("Add-Type -AssemblyName Microsoft.VisualBasic;[Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile("
          f"'{path}','OnlyErrorDialogs','SendToRecycleBin')")
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=60)
    if os.path.exists(path):
        NOTES.append(f"업로드 파일을 못 지움(엑셀에 열려 있음?) — {os.path.basename(path)} 닫고 지울 것")
    else:
        print(f"[정리] {os.path.basename(path)} 휴지통으로")


def file_away(src, firm, ym):
    """노임내역 원본을 김은정 거래처\\1.법인\\YYYY년 법인자료\\상호\\원천\\M월 로 옮김 (폴더 없거나 같은 이름 있으면 그대로 둠)."""
    d = FIRM_DIR.format(y=ym[:4], firm=firm, m=int(ym[4:]))
    dst = os.path.join(d, os.path.basename(src))
    if os.path.dirname(src) == d:
        return
    if not os.path.isdir(d) or os.path.exists(dst):
        NOTES.append(f"노임내역을 못 옮김 — {'폴더 없음' if not os.path.isdir(d) else '같은 이름 파일 있음'}: {d}")
        return
    shutil.move(src, dst)
    print(f"[정리] 노임내역 원본 → {dst}  (다음 단계는 이 경로로)")
    subprocess.run(["explorer.exe", d])   # 폴더 열어 보여 주기 (사용자 지시). /select 는 파일 이름 괄호 때문에 "문서" 가 열려서 폴더만 연다


def sa_tab(p):
    b = p.chromium.connect_over_cdp(CDP)
    tabs = [x for c in b.contexts for x in c.pages if "SWSA0113" in x.url]
    if len(tabs) != 1:
        sys.exit(f"일용직급여일괄입력 탭 {len(tabs)}개 — 그 회사 화면 하나만 열어 두고 다시")
    return b, tabs[0]


def opt(name):
    return sys.argv[sys.argv.index(name) + 1] if name in sys.argv[:-1] else None


def main():
    month, fopt = opt("--month"), opt("--firm") or "피티솔루션"
    args = [a for a in sys.argv[1:] if not a.startswith("--") and a not in (month, fopt)]
    if "--selftest" in sys.argv:
        return slip_selftest()
    if not args and month:   # "피티솔루션 일용직 분개": 원천\M월 폴더의 노임내역 (업로드 때 옮겨 둔 것)
        y, m = month.split("-"); d = FIRM_DIR.format(y=y, firm=fopt, m=int(m))
        fs = [os.path.join(d, f) for f in (os.listdir(d) if os.path.isdir(d) else []) if "개인별노임내역" in f and f"{y}.{m}" in f and f.lower().endswith(".xls")]
        if len(fs) != 1:
            sys.exit(f"[멈춤] {d} 에 {y}.{m} 노임내역 {len(fs)}개 — 하나가 아님, 파일을 인자로")
        args = fs; print(f"[파일] {os.path.basename(fs[0])}")
    if not args:
        sys.exit(__doc__)
    t0 = time.perf_counter()
    tmp = tempfile.mkdtemp()
    atexit.register(shutil.rmtree, tmp, True)   # 노임내역 변환본(개인정보) 남기지 않음 (사용자 지시 2026-12-11)
    firm, people, total = parse(os.path.abspath(args[0]), tmp)
    print(f"[읽기] {firm} 일용직 {len(people)}명, 현장 줄에서 최종근무일")
    bad = check(people, total)
    if bad:
        print("[멈춤] 노임내역 검산 문제:\n  " + "\n  ".join(bad)); sys.exit(1)
    print("[검산] 사람별 공제합계·실지급액, 전체 총합계 모두 같음")
    step("노임내역 읽기·검산", t0)
    ym = people[0]["ym"].replace(".", "")
    if "--slip" in sys.argv or "--slip-apply" in sys.argv:
        slip(firm, ym, people, "--slip-apply" in sys.argv)
        print("[시간] " + " / ".join(T))
        print("[개선점] " + (" / ".join(NOTES) if NOTES else "이번 실행에서 새로 눈에 띈 것 없음")); return
    out = os.path.join(DESK, f"{firm}_일용직급여일괄입력_{ym}.xls")
    web = any(f in sys.argv for f in ("--apply", "--check", "--close", "--print", "--efile"))
    if "--check" not in sys.argv and ("--apply" in sys.argv or not web):
        t0 = time.perf_counter()
        build(people, out, tmp)
        bad = recheck(people, out, tmp)
        print(f"[저장] {out}")
        print("[재검사] " + ("통과 — 저장본 줄마다 노임내역과 같음" if not bad else "다름: " + ", ".join(bad)))
        step("서식 작성·재검사", t0)
        if bad:
            sys.exit(1)
    if web:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b, sa = sa_tab(p)
            print("[화면]", sa.title())
            if firm not in sa.title():
                sys.exit(f"[멈춤] 열린 화면 회사가 노임내역 회사({firm})와 다름")
            if "--apply" in sys.argv:
                upload(sa, out, ym, people)
            if "--apply" in sys.argv or "--check" in sys.argv:
                if not wcheck(sa, ym, people):
                    sys.exit("[멈춤] 대조가 다름 — 마감·전자신고 안 함 (업로드 파일은 남겨 둠)")
                if "--apply" in sys.argv:
                    recycle(out)
                    file_away(os.path.abspath(args[0]), firm, ym)
            if "--close" in sys.argv:
                close(sa, ym, people)
            if "--print" in sys.argv:
                print_open(sa, ym, people)
            if "--efile" in sys.argv:
                efile(b, firm, ym, people)
    print("[시간] " + " / ".join(T))
    print("[개선점] " + (" / ".join(NOTES) if NOTES else "이번 실행에서 새로 눈에 띈 것 없음"))


# 노임내역 이름 ≠ 일반전표 거래처 이름 (2026-12-11 피티솔루션, 9·10월 현장인건비 줄 거래처로 짝지음 — 짐작, 사용자 확인 대상)
ALIAS = {"수팀": "KHYSOTHIM", "힌낭HINNANG": "힌남HINHANG", "솜밧": "솜밧SOKHEANGS"}


def nkey(s):
    import unicodedata
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s or ""))).upper()


def amt_(r):
    return int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)


def people_codes(A, people):
    """일반전표 줄들의 거래처명 → 사람별 코드 하나. → ([(이름, 코드, 실지급)], [못 찾은 사람 글자])"""
    codes = {}
    for r in A:
        c = str(r.get("cd_trade") or "").strip()
        if c: codes.setdefault(nkey(r.get("nm_trade")), set()).add(c)
    out, bad = [], []
    for p in people:
        if not p["net"]: continue
        cs = codes.get(ALIAS.get(nkey(p["name"]), nkey(p["name"])), set())
        if len(cs) != 1: bad.append(f"{p['name']} 거래처 코드 {len(cs)}개")
        else: out.append((p["name"], next(iter(cs)), p["net"]))
    return out, bad


def labor(G):
    return [i for i, r in enumerate(G) if r.get("cd_acctit") == "26200" and str(r.get("ty_gubn")) == "4" and "인건비" in str(r.get("nm_remark"))]


def slip_plan(G, ppl):
    """G: 말일 하루 일반전표, ppl: people_codes 결과. 미지급비용(26200) 대변·거래처 빈칸·적요 '인건비' 줄이 딱 하나이고
    금액 = 실지급 합 → (줄 번호, None). 이미 사람별로 나뉘어 같으면 (None, '이미 나눔'), 아니면 (None, 멈춤 글자)."""
    L = labor(G); hit = [i for i in L if not str(G[i].get("cd_trade") or "").strip()]
    if not hit and L and sorted((str(G[i]["cd_trade"]).strip(), amt_(G[i])) for i in L) == sorted((c, v) for _, c, v in ppl):
        return None, "이미 나눔"
    if len(hit) != 1:
        return None, f"말일 미지급비용 거래처 빈 '인건비' 줄 {len(hit)}개 — 하나가 아님(회계전표처리 전이거나 손으로 고친 중?)"
    if amt_(G[hit[0]]) != sum(v for *_, v in ppl):
        return None, "미지급비용 줄 금액 ≠ 노임내역 실지급 합"
    return hit[0], None


def slip(firm, ym, people, apply):
    """조회는 말일 하루 + 지난달 말일 하루(지난달 나눈 줄에 사람 코드가 있음). 못 찾은 사람이 있을 때만 1월~말일 전체(약 10초 더)."""
    import calendar, json
    from playwright.sync_api import sync_playwright
    sys.path.insert(0, HERE)   # python -I 는 스크립트 폴더를 안 넣음
    import wehago_research_salary_axtax as W, wehago_slip_trade_axtax as ST
    t0 = time.perf_counter(); W.FIRM = firm
    y, m = int(ym[:4]), int(ym[4:])
    md = f"{m:02d}{calendar.monthrange(y, m)[1]:02d}"
    pmd = f"{m - 1:02d}{calendar.monthrange(y, m - 1)[1]:02d}" if m > 1 else None
    with sync_playwright() as pw:
        c = pw.chromium.connect_over_cdp(CDP).contexts[0]
        sa = W.open_slip(c)
        G = W.show_period(sa, md, md)
        if not G: sa.wait_for_timeout(2000); G = W.show_period(sa, md, md)
        A = (W.show_period(sa, pmd, pmd) if pmd else []) + G
        ppl, bad = people_codes(A, people)
        if bad:
            NOTES.append(f"지난달 말일로 못 찾은 사람 {len(bad)}명 — 1월~말일 전체 조회")
            A = W.show_period(sa, "0101", md); G = W.show_period(sa, md, md)
            ppl, bad = people_codes(A, people)
            if bad:
                sys.exit("[멈춤] 거래처 코드 못 정함: " + "; ".join(bad) + " — 새 사람이면 거래처 등록 뒤, 이름 다르면 ALIAS 에")
        i, why = slip_plan(G, ppl)
        step("일반전표 읽기·판정", t0)
        if why == "이미 나눔":
            print(f"[나누기] {md} 미지급비용 '인건비' {len(labor(G))}줄 — 이미 사람별 거래처·금액이 노임내역과 같음, 할 일 없음"); return
        if i is None:
            sys.exit(f"[멈춤] {why}")
        al = [n for n, *_ in ppl if nkey(n) in ALIAS]
        print(f"[나누기] {md} 전표 {G[i]['no_acct']} 미지급비용 한 줄 → {len(ppl)}명 (이름 다른 짝 {len(al)}명: ALIAS)")
        if not apply:
            print("[미리보기] 쓰지 않음 — 실제는 --slip-apply"); return
        t0 = time.perf_counter()
        try:
            ST.split(sa, i, G[i], ppl, acct="262")
        except W.Stop as e:
            print(f"[멈춤] {e} — 넣은 데까지는 저장됨, 화면 그대로 두고 사람 확인(이어하기 split(start=넣은 사람 수, ready=True))")
        sa.wait_for_timeout(1500); G1 = W.show_period(sa, md, md)
        bad = ST.verify(G, G1, [dict(kind="나누기", i=i, people=ppl)])
        json.dump(G1, open(os.path.join(HERE, "debug_explore", f"{firm}_미지급비용나누기_{ym}_후.json"), "w", encoding="utf-8"), ensure_ascii=False)
        step("나누기·재조회", t0)
        print("[재조회] " + ("같음 — 사람별 거래처·금액, 전표 차대, 다른 전표 그대로" if not bad else f"다름 {[b[1] for b in bad]}"))


def slip_selftest():
    G = [dict(cd_acctit="26200", ty_gubn="4", nm_remark="현장인건비", cd_trade="  ", mn_bungae2=30, no_acct=45)]
    A = [dict(nm_trade="KHY SOTHIM", cd_trade="0000002505"), dict(nm_trade="홍 길동", cd_trade="0000000001")]
    P = [dict(name="수팀", net=10), dict(name="홍길동", net=20), dict(name="영", net=0)]
    ppl, bad = people_codes(A, P)
    assert not bad and ppl == [("수팀", "0000002505", 10), ("홍길동", "0000000001", 20)], ppl
    assert slip_plan(G, ppl) == (0, None)
    done = [dict(G[0], cd_trade="0000002505", mn_bungae2=10), dict(G[0], cd_trade="0000000001", mn_bungae2=20)]
    assert slip_plan(done, ppl) == (None, "이미 나눔")
    assert slip_plan([dict(G[0], mn_bungae2=31)], ppl)[1].startswith("미지급비용 줄 금액")
    print("slip selftest 통과")


TXT = """()=>[...document.querySelectorAll('li,a,button,span,p,div,th,td,label')].filter(e=>e.offsetParent&&e.children.length==0)
          .map(e=>(e.innerText||'').trim()).filter(s=>s&&s.length<80)"""


def query(sa, ym):
    """입력 탭에서 지급월 바꾸고 조회 → 왼쪽 사원 목록 응답(batch/field)."""
    sa.get_by_role("button", name="일용직급여일괄입력", exact=True).click(); sa.wait_for_timeout(1500)
    box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^\d{4}\.\d{2}")))
    if box.count() != 1:
        sys.exit(f"지급월 칸 {box.count()}개 — 멈춤")
    box.click(); sa.keyboard.type(ym, delay=60); sa.keyboard.press("Tab"); sa.wait_for_timeout(500)
    if not box.inner_text().startswith(f"{ym[:4]}.{ym[4:]}"):
        sys.exit("지급월 칸 확인 실패 — 멈춤")
    with sa.expect_response(lambda r: "/swsa0113/batch/field" in r.url, timeout=30000) as rr:
        sa.locator("button:visible", has_text="조회").last.click()
    body = rr.value.json(); sa.wait_for_timeout(1500)
    return body


def upload(sa, out, ym, people):
    if True:
        t0 = time.perf_counter()
        before = query(sa, ym)
        if before.get("emp_list") or before["lmemp_data"][0]["count_emp"]:
            sys.exit("[멈춤] 그 달에 이미 자료가 있음 — 추가로 올리면 겹침, 사람이 정할 것")
        icons = sa.locator("button.WSC_LUXButton:visible")
        bx = [icons.nth(i).bounding_box() for i in range(icons.count())]
        top = [i for i, x in enumerate(bx) if x and x["y"] < 100 and x["width"] < 50 and x["x"] > 500]
        icons.nth(top[-1]).click(); sa.wait_for_timeout(1000)   # 오른쪽 끝 '기능'
        sa.get_by_text("엑셀서식 불러오기", exact=True).click(); sa.wait_for_timeout(1500)
        sa.get_by_text("기존 데이터 삭제안하고 추가불러오기", exact=True).click()
        sa.get_by_text("매일지급", exact=True).click()
        sa.get_by_text("엑셀서식에 입력된 소득(지방)세 값으로 업로드합니다.", exact=True).click()
        sa.wait_for_timeout(500); sa.screenshot(path=os.path.join(tempfile.gettempdir(), "daily_dialog.png"))
        state = sa.evaluate("""(ts)=>ts.map(t=>{const e=[...document.querySelectorAll('*')].find(x=>x.children.length==0&&(x.innerText||'').trim()==t&&x.offsetParent);
            let a=e;for(let i=0;i<4&&a;i++){const inp=a.querySelector('input');if(inp)return inp.checked;a=a.parentElement}return null})""",
                            ["기존 데이터 삭제안하고 추가불러오기", "매일지급", "엑셀서식에 입력된 소득(지방)세 값으로 업로드합니다."])
        print("[선택]", state)
        if state != [True, True, True]:
            sys.exit("[멈춤] 불러오기 창 선택이 예상과 다름 — 창은 열린 채, 사람이 확인")
        seen = set(sa.evaluate(TXT))
        with sa.expect_file_chooser(timeout=15000) as fc:
            sa.get_by_role("button", name="엑셀서식불러오기").click()
        fc.value.set_files(out)
        try:
            sa.get_by_text("엑셀 불러오기가 완료되었습니다.").wait_for(timeout=60000)
        except Exception:
            sa.screenshot(path=os.path.join(tempfile.gettempdir(), "daily_after.png"))
            sys.exit(f"[멈춤] 완료 창이 안 뜸 — 화면 {tempfile.gettempdir()}\\daily_after.png, 뜬 글자 "
                     f"{[s for s in sa.evaluate(TXT) if s not in seen][:20]}")
        print("[업로드] 엑셀 불러오기가 완료되었습니다 (마감월 자료는 반영 안 됨)")
        sa.get_by_role("button", name="확인").last.click(); sa.wait_for_timeout(1000)
        step("업로드", t0)


PERSON = (("days", "num_dutydd"), ("last", "str_5"), ("pay", "am_totpay"), ("tax", "am_incomtax"), ("local", "am_resitax"),
          ("emp", "mn_1"), ("pen", "mn_2"), ("hea", "mn_3"), ("care", "mn_4"))


def details(sa, emps):
    """왼쪽 사원 줄을 ↓ 로 옮겨 다니며 batch/detail 응답을 cd_emp 별로 모음 (읽기)."""
    from urllib.parse import urlparse, parse_qs
    got, seen = {}, [0]
    def on(r):
        if "/swsa0113/batch/detail" in r.url:
            seen[0] += 1
            try:
                got[parse_qs(urlparse(r.url).query)["cd_emp"][0]] = r.json()
            except Exception:
                pass
    cdp = sa.context.new_cdp_session(sa)   # 캐시(304 빈 응답)면 못 읽어 줄마다 3초씩 기다렸음 → 대조 동안 캐시 끔
    cdp.send("Network.enable"); cdp.send("Network.setCacheDisabled", {"cacheDisabled": True})
    sa.on("response", on)
    def settle(n0):   # 응답이 오면 바로 다음 줄
        for _ in range(30):
            sa.wait_for_timeout(50)
            if seen[0] > n0:
                break
    sa.mouse.click(80, 293); settle(0)   # 첫 사원 줄 (이미 골라져 있으면 응답이 안 옴 → ↓↑ 로 다시 고름)
    if not seen[0]:
        sa.keyboard.press("ArrowDown"); settle(0); n0 = seen[0]; sa.keyboard.press("ArrowUp"); settle(n0)
    for key in ("ArrowDown", "ArrowUp"):
        for _ in range(len(emps) + 2):
            if all(e["cd_emp"] in got for e in emps):
                break
            n0 = seen[0]; sa.keyboard.press(key); settle(n0)
            if seen[0] == n0:
                break   # 끝 줄 — 반대로
    cdp.send("Network.setCacheDisabled", {"cacheDisabled": False}); cdp.detach()
    sa.remove_listener("response", on)
    return got


def wcheck(sa, ym, people):
    if True:
        t0 = time.perf_counter()
        body = query(sa, ym)
        after = body["lmemp_data"][0]
        want = {"count_emp": len(people), "sum_totpay": sum(p["pay"] for p in people),
                "sum_incomtax": sum(p["tax"] for p in people), "sum_resitax": sum(p["local"] for p in people),
                "sum_mn_1": sum(p["emp"] for p in people), "sum_mn_2": sum(p["pen"] for p in people),
                "sum_mn_3": sum(p["hea"] for p in people), "sum_mn_4": sum(p["care"] for p in people)}
        diff = [k for k in want if round(after.get(k) or 0) != want[k]]
        print("[재조회 대조] 인원·총지급·소득세·지방세·고용·연금·건강·요양 " + ("모두 같음" if not diff else f"다름: {diff}"))
        # 사람별: 주민번호로 짝 → 상세 줄(지급월·귀속월 = 그 달) 하나와 9칸 대조
        emps = body["emp_list"]
        by = {e["no_social"]: e for e in emps}
        got = details(sa, emps)
        mm, bad, same = ym[4:], [], 0
        for p in people:
            e = by.get(p["rrn"].replace("-", ""))
            if not e:
                bad.append(f"노임내역 {p['row']}행: 위하고 목록에 없음"); continue
            rows = [d for d in got.get(e["cd_emp"], []) if d.get("ym_pay") == mm and d.get("ym_rvrs") == mm]
            if len(rows) != 1:
                bad.append(f"노임내역 {p['row']}행(사원 {e['cd_emp']}): 그 달 줄 {len(rows)}개"); continue
            d = rows[0]
            diffs = [w for k, w in PERSON if round(float(d.get(w) or 0)) != round(float(p[k]))]
            if round(float(d.get("am_freeincom") or 0)):
                diffs.append("비과세")
            if diffs:
                bad.append(f"노임내역 {p['row']}행(사원 {e['cd_emp']}): 다름 {diffs}")
            else:
                same += 1
        extra = len(emps) - len({p["rrn"].replace("-", "") for p in people} & set(by))
        print(f"[사람별 대조] {len(people)}명 중 9칸(일수·최종근무일·총지급·소득세·지방세·고용·연금·건강·요양) 모두 같음 {same}명"
              + (f", 위하고에만 있는 사원 {extra}명" if extra else ""))
        for x in bad:
            print("  " + x)
        pay = {}
        for e in emps:
            pay[e["fg_pay_text"]] = pay.get(e["fg_pay_text"], 0) + 1
        print("[급여지급방법(사원등록)]", pay)
        if extra:
            NOTES.append(f"위하고에만 있는 사원 {extra}명 — 노임내역에 빠졌는지 확인")
        step("재조회·사람별 대조", t0)
        return not diff and not bad


def confirm(sa, text, button="확인", timeout=10000):
    """뜬 창 글자가 맞을 때만 그 버튼을 누름. 다른 창이면 멈춤."""
    try:
        sa.get_by_text(text).first.wait_for(timeout=timeout)
    except Exception:
        sys.exit(f"[멈춤] '{text}' 창이 안 뜸 — 뜬 글자: {sa.evaluate(TXT)[-15:]}")
    sa.get_by_role("button", name=button, exact=True).last.click(); sa.wait_for_timeout(1500)


def stmt_tab(sa, ym):
    """지급명세서(제출집계표) 탭, 지급기간이 그 달인지 확인 → 마감합계·총합계 줄."""
    sa.get_by_role("button", name="지급명세서(제출집계표)", exact=True).click(); sa.wait_for_timeout(2500)
    want = f"{ym[:4]}.{ym[4:]}"
    if sa.locator("span.fakeinput:visible", has_text=want).count() != 1:
        box = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^\d{4}\.\d{2}")))
        box.first.click(); sa.keyboard.type(ym, delay=60); sa.keyboard.press("Tab"); sa.wait_for_timeout(500)
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(3000)
        if sa.locator("span.fakeinput:visible", has_text=want).count() != 1:
            sys.exit("[멈춤] 지급명세서 탭 지급기간을 그 달로 못 바꿈")
    L = [t for t in sa.evaluate("()=>document.body.innerText").split("\n") if t.strip()]
    i, j = L.index("마감합계"), L.index("총합계")
    return L[i + 1:i + 7], L[j + 1:j + 7]


def close(sa, ym, people):
    """입력 탭 '완료' → 지급명세서 탭 '마감'. 이미 된 단계는 건너뜀 (2026-12-11 피티솔루션 11월로 확인한 창 순서)."""
    t0 = time.perf_counter()
    query(sa, ym)
    btns = [b.strip() for b in sa.locator("button:visible").all_inner_texts()]
    if "완료해제" in btns or "마감해제" in btns:
        print("[완료] 이미 완료됨 — 건너뜀")
    else:
        sa.get_by_role("button", name="완료", exact=True).click(); sa.wait_for_timeout(1000)
        confirm(sa, "해당 월의 데이터를 완료하시겠습니까?")
        sa.get_by_role("button", name="완료해제", exact=True).wait_for(timeout=15000)
        print("[완료] 완료함 (제목 옆 '완료')")
    closed, tot = stmt_tab(sa, ym)
    if closed == tot and tot[0] == str(len(people)):
        print("[마감] 이미 마감됨 — 마감합계 = 총합계, 건너뜀")
    else:
        sa.get_by_role("button", name="마감", exact=True).click(); sa.wait_for_timeout(1000)
        confirm(sa, f"{len(people)}명의 사원을 마감하시겠습니까?")       # 인원이 다르면 여기서 멈춤
        if sa.get_by_role("button", name="확인(Tab)").count():           # 신고 DATA 적법성 안내 (Esc 금지)
            sa.get_by_role("button", name="확인(Tab)").click(); sa.wait_for_timeout(3000)
        closed, tot = stmt_tab(sa, ym)
        if closed != tot or tot[0] != str(len(people)):
            sys.exit(f"[멈춤] 마감 뒤 마감합계 ≠ 총합계 (마감 인원 {closed[:1]})")
        print(f"[마감] 마감함 — 마감합계 = 총합계, {len(people)}명")
    step("완료·마감", t0)


def print_open(sa, ym, people):
    """지급명세서 탭 전체 체크 → 아래 '인쇄' → Duzon PrintDialog(wehagoprint2.exe). '인쇄하기'는 화면으로 누름."""
    t0 = time.perf_counter()
    stmt_tab(sa, ym)
    sa.mouse.click(74, 450); sa.wait_for_timeout(1000)               # 표 머리 전체 체크칸 (shortcut: 좌표, 화면 배치가 바뀌면 고칠 것)
    if not sa.get_by_text(f"{len(people)}건 선택됨").count() and not sa.get_by_text(re.compile(rf"^{len(people)}건")).count():
        sys.exit(f"[멈춤] 전체 체크 실패 — '{len(people)}건 선택됨' 안 보임")
    sa.get_by_role("button", name="인쇄", exact=True).last.click(); sa.wait_for_timeout(4000)
    print("[출력] 인쇄 창(Duzon PrintDialog) 열림 — 프린터 삼성 M263x 확인 후 '인쇄하기' (다른 모니터일 수 있음)")
    step("출력 창 열기", t0)


def efile(b, firm, ym, people):
    """사무소 SmartA 일용직 전자신고(SWER0106): 수임처 칸에 이 회사만 → 데이터 조회 → 체크 → 제작(F4) → 비밀번호는 사람."""
    t0 = time.perf_counter()
    spec = importlib.util.spec_from_file_location("efile", os.path.join(HERE, "wehago_efile_axtax.py"))
    e = importlib.util.module_from_spec(spec); spec.loader.exec_module(e)
    sa = b.contexts[0].new_page()
    try:
        e.open_screen(sa, "SWER0106")
        if sa.locator("span.fakeinput:visible", has_text=f"{ym[:4]}.{ym[4:]}").count() != 1:
            sys.exit("[멈춤] 일용직 전자신고 지급기간이 그 달이 아님 (기본=지난달) — 사람이 바꾼 뒤 다시")
        sa.locator("span.fakeinput:visible", has_text="수임처명, 사업자번호로 검색").click(); sa.wait_for_timeout(600)
        if sa.evaluate("()=>document.activeElement.tagName") != "INPUT":
            sa.keyboard.press("x"); sa.wait_for_timeout(300)           # 첫 키는 편집칸을 여는 데 먹힘
        sa.evaluate("()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
        sa.keyboard.insert_text(firm); sa.wait_for_timeout(400)
        if sa.evaluate("()=>document.activeElement.value") != firm:
            sys.exit("[멈춤] 수임처 칸 입력 확인 실패")
        sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
        if not sa.get_by_text("1개수임처 선택").count():
            sys.exit("[멈춤] 수임처 검색 결과가 하나가 아님 — 사람이 고를 것")
        sa.get_by_role("button", name="확인(enter)").click(); sa.wait_for_timeout(800)
        sa.get_by_role("button", name="데이터 조회").click()
        for _ in range(40):
            sa.wait_for_timeout(1500)
            rows = e.read_rows(sa)
            if rows and "불러오고 있습니다" not in sa.evaluate("()=>document.body.innerText"):
                break
        info = sa.evaluate("()=>{const d=Grids.getActiveGrid().getDataProvider();return [d.getRowCount(),d.getValue(0,'YM_PAY'),d.getValue(0,'NUM_CNTIL')]}")
        if not rows or info[0] != 1 or info[1] != ym or firm not in e.norm(rows[0][0]) or str(rows[0][2]) == "1" \
                or int(info[2] or 0) != len(people):
            sys.exit(f"[멈춤] 전자신고 목록 확인 실패 (줄 {info[0]}, 월 {info[1]}, 인원 {info[2]}) — 마감 먼저?")
        r, foot = e.check_rows(sa, [0])
        print("[전자신고]", foot)
        if r["n"] != 1:
            sys.exit("[멈춤] 체크 1곳 아님")
        step("전자신고 조회·체크", t0); t0 = time.perf_counter()
        files = e.make(sa, print)
        print(f"[전자신고] 바탕화면 새 파일: {files or '못 찾음 — 비밀번호 창이 제작 없이 닫혔을 수 있음, 다시 --efile'}")
        if not files:
            NOTES.append("전자신고 파일이 안 생김 — 비밀번호 창에서 '전자신고 파일 제작(Enter)'을 눌렀는지")
        step("전자신고 제작(사람 비밀번호 포함)", t0)
    finally:
        sa.close()


if __name__ == "__main__":
    main()
