# -*- coding: utf-8 -*-
"""명령: "2025년보다 이익 많이 나는 회사 체크" (2026-12-24, 읽기만 — 위하고 자료를 고치지 않음)
김은정 담당거래처 명단(플레이모도 제외) 회사마다 SmartA 회계 한 탭에서
합계잔액시산표(SACL0104)·재무상태표(SACL0105)·손익계산서(SACL0106)를 조회만 해 debug_explore\\이익비교\\자료\\NNN.json 에 두고(--read),
그 자료로 2026 추정이익 ↔ 2025 세전이익(손익계산서 전기 칸)을 비교해 바탕화면 '2025대비 이익증가_YYYYMMDD.xlsx' 로 낸다.
★결산 전 위하고 손익계산서는 상품 매입·제조/공사원가가 빠져 이익이 부풀어 있다 → 매출원가가 아직 0 인 회사는
  추정이익 = 손익계산서 세전이익 − 재고계정 늘어난 돈(지금 잔액 − 전기말, 기말재고=기초재고로 가정) − 제조·도급·분양원가 계정(5~7xx) 잔액.
  매출원가가 이미 있으면 손익계산서 그대로. ★손익계산서는 12/31 전표까지, 시산표는 조회일까지다(12월 급여·감가상각만큼 다름).
사용: python -I wehago_profit_up_axtax.py --read [--rows 1,5-9] [--redo]
      python -I wehago_profit_up_axtax.py            엑셀 + 저장 뒤 재검사
      python -I wehago_profit_up_axtax.py --selftest"""
import sys, os, re, json, time, argparse, datetime, glob, subprocess, unicodedata
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm
import wehago_book_check_axtax as B
import wehago_except3_axtax as E   # 회사 여는 잠금(lock) 같이 씀

DATA = os.path.join(cm.WORK, "debug_explore", "이익비교", "자료")
TODAY = datetime.date.today()
MENUS = (("SACL0106", "pl"), ("SACL0104", "tb"), ("SACL0105", "bs"))   # 재무상태표는 조회 뒤 잉여금 차액 안내 창이 떠 다음 화면을 막음 → 맨 끝
STOCK = re.compile(r"^(상품|제품|반제품|원재료|부재료|재공품|미착품|식료품|식재료|저장품|의약품|소모품|가설재|미완성|완성)")


def close_dlg(sa):
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click(); sa.wait_for_timeout(500)


def query(sa, menu):
    """조회 버튼 → 그 화면 GET 응답(JSON). 필요한 응답이 올 때까지만 기다림"""
    want = {"SACL0104": "sacl0104/account/", "SACL0105": "sacl0105/main/", "SACL0106": "sacl0106/0/"}[menu]
    ok = lambda r: "api.wehago.com/smarta/" + want in r.url and r.request.method == "GET" and r.status == 200
    btn = sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last
    with sa.expect_response(ok, timeout=90000) as ri: btn.click()
    return ri.value.json()


def others():
    """검색칸을 같이 쓰는 다른 위하고 스크립트(같은 잠금을 쓰는 except3·entcode 제외). 2시간 넘은 것은 멈춘 것으로 보고 무시"""
    ps = ("Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | ? {$_.ProcessId -ne " + str(os.getpid()) +
          " -and $_.CreationDate -gt (Get-Date).AddHours(-2) -and $_.CommandLine -match 'wehago_|settlement_|dohwa_|social_ins|ilove_' "
          "-and $_.CommandLine -notmatch 'except3|entcode|profit_up'} | % {$_.CommandLine}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, errors="replace", timeout=60)
    if r.returncode: raise SystemExit("다른 작업이 도는지 확인 못 함 — 중단")
    return r.stdout.strip()


def right(sa, name):
    k = lambda t: re.sub(r"\(주\)|주식회사|유한회사|[()㈜\s]", "", unicodedata.normalize("NFKC", t))
    n, h = k(name), k(sa.title().split(" - ", 1)[-1])
    return any(n[i:i + 3] in h for i in range(max(1, len(n) - 2)))   # 68번은 명단과 앞말이 달라 이어진 3글자


def read_firm(ctx, main, name, biz, pick):
    for _ in range(120):
        if not others(): break
        time.sleep(10)
    else: raise SystemExit("다른 위하고 작업이 20분 넘게 돌고 있음 — 중단(나중에 다시 돌리면 이어서)")
    info = {}; cmo = B.open_sa(ctx, main, biz, name, pick, info)
    with E.lock(): sa = cmo.__enter__()
    try:
        close_dlg(sa)
        if not right(sa, name): raise cm.Fail("SmartA 탭이 다른 회사")
        d = {"card": info.get("card"), "title": sa.title(), "read": f"{datetime.datetime.now():%Y-%m-%d %H:%M}"}
        for i, (menu, key) in enumerate(MENUS):
            if i == 0:
                sa.locator("a#menu_5").first.click(timeout=15000); sa.wait_for_timeout(1000)
                sa.locator(f"a#{menu}.text_link").first.click(timeout=15000)
            else:
                sa.evaluate("m=>{location.hash=location.hash.replace(/SACL\\d{4}/,m)}", menu)
            sa.wait_for_url(re.compile(menu), timeout=20000); sa.wait_for_timeout(3500)
            close_dlg(sa)
            if i == 0:
                g = re.search(r"(\d{4})\.(\d\d)\.(\d\d)\s*~\s*(\d{4})\.(\d\d)\.(\d\d)", sa.locator("body").inner_text()[:3000])
                d["gisu"] = ["".join(g.groups()[:3]), "".join(g.groups()[3:])] if g else None
            try: d[key] = query(sa, menu)
            except Exception as e: raise cm.Fail(f"{menu} 조회 실패 — {type(e).__name__}")
            if key == "tb" and not d["tb"].get("main_rows"):   # '데이터가 존재하지 않습니다' 창이 뜸 — 비교할 장부 없음
                d["bs"] = None; break
            if key == "tb":   # '대차차액 발생 전표를 확인하시겠습니까?' 창이 다음 화면을 막음 → 취소(창만 닫힘)
                sa.wait_for_timeout(1500)
                if sa.get_by_text("대차차액 발생 전표를 확인하시겠습니까").locator("visible=true").count():
                    sa.get_by_role("button", name="취소", exact=True).locator("visible=true").last.click(timeout=8000); d["chadae"] = True
                    sa.wait_for_timeout(500)
        if not right(sa, name): raise cm.Fail("읽는 사이 다른 회사로 바뀜")
        return d
    finally:
        cmo.__exit__(None, None, None)


def data_files(no):
    one = os.path.join(DATA, f"{no:03d}.json")
    return [one] if os.path.exists(one) else sorted(glob.glob(os.path.join(DATA, f"{no:03d}-*.json")))


def do_read(T, redo):
    from playwright.sync_api import sync_playwright
    os.makedirs(DATA, exist_ok=True); L = cm.Laps()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]; main = cm.wehago_main(ctx)
        for no, name, biz in T:
            if not redo and data_files(no): print(f"{no}: 자료 있음 — 건너뜀", flush=True); continue
            picks = [None]
            while picks:
                pick = picks.pop(0); t0 = time.time()
                try:
                    d = dict(read_firm(ctx, main, name, biz, pick), no=no, biz=biz)
                    f = os.path.join(DATA, f"{no:03d}.json" if pick is None else f"{no:03d}-{pick + 1}.json")
                    with open(f, "w", encoding="utf-8") as h: json.dump(d, h, ensure_ascii=False)
                    print(f"{no}{'' if pick is None else f'-{pick + 1}'}: " + f"시산표 {len(d['tb'].get('main_rows') or [])} 손익 {len(d['pl'] or [])}줄" + f" ({time.time() - t0:.0f}초)", flush=True)
                except B.Many as e:
                    print(f"{no}: 상호 맞는 회사 {e.args[0]}곳 — 모두 읽음", flush=True); picks = list(range(e.args[0]))
                except SystemExit: raise
                except Exception as e: print(f"{no}: 실패 — {type(e).__name__} {str(e)[:120]}", flush=True)
                cm.rest(2, 4)
    L.lap("읽기"); print(L)


# ---------- 계산 (브라우저 없음) ----------
def won(v):
    return int(float(str(v or 0).replace(",", "")))


SEASON = re.compile(r"감가상각비|무형.*상각비|^퇴직급여|대손상각비")   # 보통 결산 때 한 번에 넣는 비용


def pretax(pl, now):
    """머리 줄로 세전이익 = Ⅰ−Ⅱ−Ⅳ+Ⅵ−Ⅶ. Ⅷ 줄은 '손실'일 때 부호가 떨어져 있어 크기만 대조"""
    c = "mn_total2" if now else "mn_btotal2"; h = {}
    for r in pl:
        m = re.match(r"([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\.", (r["nm_acctit"] or "").strip())
        if m: h[m.group(1)] = won(r[c])
    if "Ⅰ" not in h or "Ⅷ" not in h: raise cm.Fail("손익계산서 머리 줄 없음")
    p = h["Ⅰ"] - h.get("Ⅱ", 0) - h.get("Ⅳ", 0) + h.get("Ⅵ", 0) - h.get("Ⅶ", 0)
    if abs(p) != abs(h["Ⅷ"]): raise cm.Fail("손익계산서 세전이익 합이 안 맞음")
    return h["Ⅰ"], p, h.get("Ⅱ", 0)


def calc(d):
    rows = d["tb"].get("main_rows") or []
    if not rows or not d["pl"]: raise cm.Fail("시산표·손익 0줄(새 회사 또는 자료 없음)")
    sec = B.sections(d["tb"]); tb = {}
    for r in rows:
        c = str(r.get("cd_acctit") or "")
        if r["gubun"] == 3 and re.fullmatch(r"\d{5}", c): tb[c] = ((r["nm_acctitpr"] or "").strip(), won(r["llp"]) - won(r["rrp"]))
    s26, p26, cogs = pretax(d["pl"], True); s25, p25, _ = pretax(d["pl"], False)
    pl = {c: v for c, v in tb.items() if sec.get(c, (0,))[0]}
    closed = cogs > 0   # 매출원가가 이미 잡힘 = 결산분개 있음 → 손익계산서 그대로
    mfg = 0 if closed else sum(v for c, (n, v) in pl.items() if "50000" <= c < "80000")
    stock = {c for c, (n, v) in tb.items() if not sec.get(c, (0,))[0] and "14000" <= c < "17500" and STOCK.match(n)}
    prev = {}
    for r in d["bs"]["main"]:
        c = str(r.get("cd_acctit") or "")
        if "14000" <= c < "17500" and STOCK.match((r["nm_acctit"] or "").strip()): prev[c] = won(r["jun_mn_bungae"])
    dst = 0 if closed else sum(tb[c][1] for c in stock) - sum(prev.values())
    x = lambda col: sum(won(r[col]) for r in d["pl"] if SEASON.search((r["nm_acctit"] or "").strip()))
    gap = max(0, x("mn_btotal1") - x("mn_total1"))
    return dict(s25=s25, s26=s26, p25=p25, p26=p26, stock=dst, mfg=mfg, est=p26 - dst - mfg, gap=gap, closed=closed)


KINDS = ["이익 증가", "증가(결산비용 넣으면 뒤집힘)", "확인필요(비용 덜 입력 의심)", "적자 줄어듦(아직 적자)", "증가 아님", "비교불가", "못 읽음"]
UP = KINDS[:4]


def judge(v):
    if not v["s25"] and not v["p25"]: return "비교불가"
    if v["est"] <= v["p25"]: return "증가 아님"
    if v["est"] <= 0: return UP[3]
    if v["s25"] > 0 and v["s26"] > 0 and v["est"] / v["s26"] - v["p25"] / v["s25"] >= 0.2: return UP[2]   # 이익율이 20%p 넘게 뜀 = 비용이 덜 들어간 장부로 의심(짐작)
    if v["s26"] > 0 and v["est"] / v["s26"] >= 0.9 and (v["s25"] <= 0 or v["p25"] / v["s25"] < 0.9): return UP[2]   # 비용이 매출의 10%도 안 됨(작년엔 아니었거나 작년 매출 없음) — 23·48·56번
    return UP[0] if v["est"] - v["gap"] > v["p25"] else UP[1]


def last_input(no, sfx):
    """장부점검이 받아 둔 자료로 매입매출장 마지막 입력일(없으면 빈칸)"""
    f = os.path.join(B.DATA, f"{no:03d}{sfx}.json")
    if not os.path.exists(f): return ""
    with open(f, encoding="utf-8") as h: d = json.load(h)
    x = max((str(r.get("da_date") or "") for r in d.get("sales") or []), default="")
    return f"{x[:4]}-{x[4:6]}" if x else ""


HEAD = ["번호", "상호", "구분", "판정", "2025 매출", "2026 매출", "2025 세전이익", "2026 추정이익", "늘어난 이익", "증가율", "결산비용 뺀 추정이익",
        "위하고 2026 세전이익(보정 전)", "− 재고 늘어난 돈", "− 제조·공사원가", "2025 결산비용 중 올해 아직 없는 것", "매입매출 마지막 입력", "비고"]


def build(T):
    out = []; seen = {}   # 명단에 같은 회사가 두 번(22=89, 75=90) → 앞 번호 한 줄로. 004·049 는 기수가 다른 장부라 그대로 둠
    for no, name, biz in T:
        key = re.sub(r"\D", "", str(biz))
        if key in seen: seen[key][-1] = " / ".join(x for x in (seen[key][-1], f"명단 {no}번도 같은 회사(한 번만 셈)") if x); continue
        for f in data_files(no) or [None]:
            sfx = re.search(r"\d{3}(-\d+)?\.json$", f).group(1) or "" if f else ""
            row = [f"{no}{sfx}", name, "법인" if B.corp(biz) else "개인"]; note = []
            if not f: out.append(row + ["못 읽음"] + [None] * 11 + ["", "위하고에서 자료를 못 읽음"]); seen[key] = out[-1]; continue
            with open(f, encoding="utf-8") as h: d = json.load(h)
            g = d["gisu"] or ["", ""]
            if d.get("card"): note.append("같은 사업자번호 회사 여럿 — 연 탭: " + d["title"].split(" - ", 1)[-1])
            try: v = calc(d)
            except cm.Fail as e: out.append(row + ["비교불가"] + [None] * 11 + [last_input(no, sfx), " / ".join(note + [str(e)])]); seen[key] = out[-1]; continue
            j = judge(v)
            if g[1] < f"{TODAY.year}0101": j = "비교불가"; note.append(f"올해 기수 없음({g[0]}~{g[1]})")
            elif g[1] > f"{TODAY.year}1231": j = "비교불가"; note.append(f"기수 {g[0]}~{g[1]} 가 아직 진행 중 — 작년 1년치와 비교 못 함")
            elif g[0][4:] != "0101": note.append(f"기수 {g[0]}~{g[1]} — 1월 시작 아님")
            if re.search(r"\(2기\)", d["title"]) and g[0][:4] == str(TODAY.year): note.append("작년이 첫 기수 — 2025년은 1년치가 아닐 수 있음")
            if j in UP and v["s25"] <= 0 < v["s26"]: note.append("작년 매출 없음")
            if not v["s25"] and not v["p25"]: note.append("2025년 손익 없음(새 회사 등)")
            if j in UP and v["p25"] < 0 < v["est"]: note.append("흑자 전환")
            if j in UP and v["s25"] > 0 and v["s26"] < v["s25"] / 2: note.append("올해 매출이 작년의 절반 미만")
            if d.get("chadae"): note.append("위하고 안내: 차변·대변이 안 맞는 일반전표 있음 — 전표 확인")
            if v["closed"]: note.append("매출원가가 이미 잡혀 있어 위하고 손익 그대로(재고·원가 보정 안 함)")
            out.append(row + [j, v["s25"], v["s26"], v["p25"], v["est"], v["est"] - v["p25"], round((v["est"] - v["p25"]) / v["p25"], 4) if v["p25"] > 0 else None,
                              v["est"] - v["gap"], v["p26"], v["stock"], v["mfg"], v["gap"], last_input(no, sfx), " / ".join(note)]); seen[key] = out[-1]
    return out


def save(rows):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook(); w = wb.active; w.title = "안내"
    up = [r for r in rows if r[3] in UP]
    n = lambda k, c: sum(r[3] == k and r[2] == c for r in rows)
    kinds = KINDS
    for r in [["2025년보다 이익이 많이 나는 회사", f"{TODAY:%Y-%m-%d} 위하고 조회 기준"], [], ["판정", "법인", "개인"], *[[k, n(k, "법인"), n(k, "개인")] for k in kinds], [],
              ["읽는 법"], ["2025 = 위하고 손익계산서 전기 칸(1~12월) 세전이익. 2026 = 1월~조회일 입력분 — 12월·하반기 자료가 아직 덜 들어간 회사는 달라짐(‘매입매출 마지막 입력’ 참고)."],
              ["2026 추정이익 = 위하고 세전이익(12/31 전표까지) − 올해 재고계정 늘어난 돈 − 제조·공사원가(조회일까지). 매출원가가 이미 잡힌 회사는 위하고 그대로. 결산 전 위하고 손익에는 이 둘이 빠져 이익이 부풀어 보임."],
              ["★재고는 ‘기말재고 = 기초재고’로 가정한 추정. 실제 기말재고가 늘면 이익이 더 커지고, 줄면 작아짐."],
              ["결산비용 = 감가상각비·퇴직급여·대손상각비(판매관리비 쪽). 2025년만큼 올해도 넣는다고 보고 한 번 더 뺀 값이 ‘결산비용 뺀 추정이익’. 제조원가 쪽 감가상각은 못 봄."],
              ["확인필요 = 이익율이 작년보다 20%p 이상 높아졌거나, 비용이 매출의 10%도 안 됨 → 카드·인건비·임차료 등 비용이 아직 덜 들어간 장부일 수 있음(짐작). 비용 입력을 확인한 뒤 판단할 것."],
              ["세전이익 비교이며 세무조정·개인 필요경비 불산입은 반영하지 않음."]]: w.append(r)
    w["A1"].font = Font(bold=True, size=13); w.column_dimensions["A"].width = 34
    order = lambda R: sorted(R, key=lambda r: (kinds.index(r[3]), -(r[8] or 0)))
    for t, R in (("법인 이익증가", [r for r in up if r[2] == "법인"]), ("개인 이익증가", [r for r in up if r[2] == "개인"]), ("전체", rows)):
        s = wb.create_sheet(t); s.append(HEAD)
        for r in order(R): s.append(r)
        for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7"); c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        for r in s.iter_rows(min_row=2):
            for c in r[4:15]: c.number_format = "#,##0;[Red]-#,##0"
            r[9].number_format = "0.0%"
            if r[3].value in UP: r[3].fill = PatternFill("solid", fgColor=dict(zip(UP, ("E2EFDA", "FFF2CC", "FCE4D6", "EDEDED")))[r[3].value])
        for i, wd in enumerate([7, 28, 7, 20] + [16] * 5 + [9] + [16] * 5 + [13, 60]): s.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = wd
        s.freeze_panes = "C2"; s.auto_filter.ref = s.dimensions; s.row_dimensions[1].height = 45
    path = os.path.join(cm.DESKTOP, f"2025대비 이익증가_{TODAY:%Y%m%d}.xlsx"); wb.save(path)
    # 재검사: 다시 열어 전체 시트 = 계산값, 증가 시트 = 조건 맞는 줄 전부
    back = openpyxl.load_workbook(path)
    got = {str(r[0]): list(r) for r in back["전체"].iter_rows(min_row=2, values_only=True)}
    assert len(got) == len(rows) and all([x or None for x in got[r[0]]] == [x or None for x in r] for r in rows), "전체 시트가 계산값과 다름"
    names = {str(r[0]) for t in ("법인 이익증가", "개인 이익증가") for r in back[t].iter_rows(min_row=2, values_only=True)}
    assert names == {r[0] for r in rows if r[8] is not None and r[8] > 0 and r[3] != "비교불가"}, "증가 시트에 빠지거나 더 들어간 회사"
    print("저장", path); print("재검사: 저장본 = 계산값 맞음,", len(rows), "줄")
    for k in kinds: print(f"  {k}: 법인 {n(k, '법인')} · 개인 {n(k, '개인')}")
    print("  못 읽음/비교불가:", [r[0] for r in rows if r[3] in KINDS[5:]])


def selftest():
    P = lambda n, a, b, x=0, y=0: dict(nm_acctit=n, mn_total2=a, mn_btotal2=b, mn_total1=x, mn_btotal1=y)
    R = lambda g, c, n, l, r: dict(gubun=g, cd_acctit=c, nm_acctitpr=n, llp=l, rrp=r)
    d = {"pl": [P("Ⅰ. 매출액", 1000, 800), P("Ⅱ. 매출원가", 0, 500), P("Ⅳ. 판매관리비", 100, 400), P("    감가상각비", 0, 0, 0, 50), P("Ⅷ. 법인세차감전이익", 900, 100)],
         "tb": {"main_rows": [R(1, "", "자산", 0, 0), R(3, "14600", "상품", 350, 0), R(0, "", "매출", 0, 0), R(3, "40100", "상품매출", 0, 1000),
                              R(0, "", "제조원가", 0, 0), R(3, "50300", "급여", 200, 0), R(0, "", "판매관리비", 0, 0), R(3, "80200", "직원급여", 100, 0)]},
         "bs": {"main": [dict(cd_acctit="14600", nm_acctit="상품", jun_mn_bungae="50")]}}
    v = calc(d)
    assert (v["est"], v["p25"], v["gap"]) == (1000 - 100 - 300 - 200, -100, 50) and judge(v) == UP[2]
    J = lambda p25, est, gap: judge(dict(s25=1000, s26=1000, p25=p25, est=est, gap=gap))
    assert [J(100, 120, 50), J(100, 160, 50), J(100, 100, 0), J(-100, -50, 0), J(100, 400, 0)] == [UP[1], UP[0], "증가 아님", UP[3], UP[2]]
    assert judge(dict(s25=0, s26=1000, p25=5, est=950, gap=0)) == UP[2] and judge(dict(s25=1000, s26=1000, p25=810, est=995, gap=0)) == UP[2]
    d["pl"][1]["mn_total2"], d["pl"][4]["mn_total2"] = 300, 600   # 매출원가가 잡히면 보정 안 함
    assert calc(d)["est"] == 600
    print("selftest 통과")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--read", action="store_true"); ap.add_argument("--redo", action="store_true")
    ap.add_argument("--rows", default=""); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    T = [t for t in B.load_targets(B.parse_rows(a.rows)) if not any(x in t[1] for x in B.EXCLUDE)]
    if a.read: do_read(T, a.redo)
    elif a.selftest: selftest()
    else: save(build(T))
