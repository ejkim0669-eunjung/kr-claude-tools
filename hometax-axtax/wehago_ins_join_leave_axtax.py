# -*- coding: utf-8 -*-
"""입·퇴사자 4대보험 취득·상실 신고 누락 점검 (읽기만) — 위하고 사원등록(인사) SWPM0108 입사일·퇴사일 ↔ 공단 그 달 가입자.

준비: 9333 크롬에 위하고 로그인(사람), "사회보험 조회해줘"로 바탕화면\\사회보험_YYYY년M월 을 먼저 받아 둘 것.
사용:  python -I wehago_ins_join_leave_axtax.py --read [--rows 2 3]   원천신고대상 회사 사원 읽기(탭 5개씩 겹쳐) → 사원.json
       python -I wehago_ins_join_leave_axtax.py 2026-12               대조 → 바탕화면 엑셀 + 저장 뒤 재검사
       python -I wehago_ins_join_leave_axtax.py --selftest
★신고 화면(취득·상실신고서)은 열지 않는다. 사원등록은 응답만 읽고, 화면이 스스로 보내는 PUT/DELETE 는 막는다.
★주민번호는 생년월일 6자리만 남긴다.
"""
import sys, os, re, json, glob, time, argparse, datetime
import openpyxl, pdfplumber
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_payroll_check_axtax as pc
import wehago_notice_axtax as wn

sys.stdout.reconfigure(encoding="utf-8")
WORK = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "입퇴사대조")
DATA = os.path.join(WORK, "사원.json")
DESK = r"C:\Users\admin\Desktop"
EXCLUDE = ("플레이모도",)
FILES = {"건강": "건강보험개인별내역_*.pdf", "연금": "국민연금_2차최종결정내역_*.pdf", "고용": "당월보험료부과내역조회(고용)_*.xlsx"}
dg = lambda v: re.sub(r"\D", "", str(v or ""))
nm = lambda s: re.sub(r"[\s()（）]|외국인", "", str(s or "")).upper()


key = lambda s: re.sub(r"[^0-9A-Z가-힣]", "", re.sub(r"주식회사|\(주\)|（주）|㈜", "", str(s or "")).upper())


# ── 위하고 사원 읽기 ──
def open_card(main, biz):
    """메인 검색 → 사업자번호 같은 카드(여럿이면 '원천신고') '급여' → 새 탭(다 뜨기를 기다리지 않음). (탭, None) 또는 (None, 이유).
    yearend_work.open_pay 와 같은 고르기 — 그쪽은 탭마다 6초를 세워 두어 여러 탭을 미리 띄울 수 없음."""
    if pc.is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
    box.fill(biz); box.press("Enter")
    try:      # 검색이 늦으면 앞 회사 카드가 남아 있음(2026-12-24) → 이 번호 카드가 나올 때까지
        main.locator("div.divtbl_bx:visible", has_text=f"{biz[:3]}-{biz[3:5]}-{biz[5:]}").first.wait_for(timeout=12000)
    except Exception:
        return None, "검색 결과에 이 사업자번호가 없음"
    main.wait_for_timeout(700)
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = []
    for i in range(cards.count()):
        t = re.sub(r"\s+", " ", cards.nth(i).inner_text())
        m = re.search(r"(\d{3})-(\d{2})-(\d{5})", t)
        if m and "".join(m.groups()) == biz and not t.lstrip().startswith("[XXX]") and "사용안함" not in t:
            ok.append((cards.nth(i), t))
    if len(ok) > 1:
        ok = [x for x in ok if "원천신고" in x[1]]
    if len(ok) != 1:
        return None, f"검색 결과 맞는 회사 {len(ok)}개 (카드 {cards.count()}개)"
    name = re.split(r"\d{3}-\d{2}-\d{5}", ok[0][1])[0]
    with main.expect_popup(timeout=20000) as np:
        ok[0][0].locator("button.btn_quick", has_text="급여").click()
    np.value._name = name
    return np.value, None


def start_firm(sa):
    """사원등록(인사) 화면까지 누르기만 — 응답은 sa._emp 에 쌓이고 read_firm 이 나중에 읽음."""
    menu = sa.locator("a#menu_2").first
    menu.wait_for(timeout=25000); sa.wait_for_timeout(1000)
    if pc.is_login(sa):
        raise SystemExit("SmartA 로그인 화면 — 중단")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    sa.route(re.compile(r"api\.wehago\.com/smarta/"), lambda rt: rt.abort() if rt.request.method in ("PUT", "DELETE", "PATCH") else rt.fallback())
    menu.click()
    a = sa.locator("a#SWPM0108.text_link:visible").first
    a.wait_for(timeout=10000)
    sa._emp = []
    sa.on("response", lambda r: sa._emp.append(r) if "/swpm0108/condition" in r.url else None)
    a.click()


def read_firm(sa):
    for _ in range(100):
        if sa._emp:
            break
        sa.wait_for_timeout(250)
    else:
        raise RuntimeError("사원 목록 응답 없음")
    t = sa.title().split(" - ", 1)
    if len(t) != 2 or not key(t[1]) or key(t[1]) not in key(sa._name):      # 검색 카드가 누르는 순간 바뀌면 다른 회사가 열림
        raise RuntimeError("열린 회사가 검색한 회사와 다름")
    j = sa._emp[0].json()
    ym = re.search(r"ym_insa=(\d{4})", sa._emp[0].request.post_data or "")
    return {"회사확인": True, "연도": ym and ym[1], "total": j.get("total_cnt"),
            "emp": [{"cd": e["cd_emp"], "name": e["nm_krname"], "birth": dg(e["no_social"])[:6], "enter": dg(e["da_enter"]), "leave": dg(e["da_retire"])} for e in j["emp"]]}


def read_all(rows, n=5):
    """메인 탭 하나로 회사 탭 n개를 먼저 띄우고 차례로 읽음(뜨는 시간이 겹쳐 빨라짐). 한 묶음마다 저장. 새 탭으로 메인을 더 여는 건 안 됨(2026-12-24)."""
    from playwright.sync_api import sync_playwright
    import wehago_payroll_ledger_axtax as pl
    todo = [t for t in pc.load_targets(set(rows)) if len(t[2]) == 10 and not any(x in t[1] for x in EXCLUDE)]
    old = json.load(open(DATA, encoding="utf-8")) if os.path.exists(DATA) else {}
    os.makedirs(WORK, exist_ok=True)
    first = lambda e: {"오류": str(e).splitlines()[0][:120]}
    with sync_playwright() as p:
        main = pl.main_tab(p.chromium.connect_over_cdp(pc.CDP).contexts[0]); main.bring_to_front()
        for k in range(0, len(todo), n):
            tabs = []
            try:
                for i, _, biz in todo[k:k + n]:
                    try:
                        tabs.append((i, *open_card(main, biz)))
                    except Exception as e:
                        tabs.append((i, None, first(e)["오류"]))
                bad = {}
                for i, sa, _ in tabs:
                    try:
                        if sa: start_firm(sa)
                    except Exception as e:
                        bad[i] = first(e)
                for i, sa, why in tabs:
                    try:
                        r = bad[i] if i in bad else read_firm(sa) if sa else {"오류": why}
                    except Exception as e:
                        r = first(e)
                    old[str(i)] = r
                    print(f"[명단 {i}번]", r.get("오류") or f"연도 {r['연도']} 사원 {len(r['emp'])}(표기 {r['total']}) 퇴사일 {sum(bool(e['leave']) for e in r['emp'])}", flush=True)
            finally:
                for _, sa, _ in tabs:
                    if sa: sa.close()
                json.dump(old, open(DATA, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            main.wait_for_timeout(2000)


# ── 공단 자료 ──
def pdf_text(f):
    with pdfplumber.open(f) as q:
        return "\n".join(p.extract_text() or "" for p in q.pages)


def health(t):
    """'주민번호 요양 …' 줄 위쪽의 '성명 보수월액 산출보험료' 줄이 한 사람. 산출보험료 0 = 정산만(이미 상실 처리된 사람)."""
    L, out = t.splitlines(), []
    for i, s in enumerate(L):
        m = re.match(r"(\d{6})-\d\*+ 요양", s)
        if not m:
            continue
        rest = any(" 건강 " in x and "휴직" in x for x in L[max(i - 3, 0):i] if not re.match(r"\d{6}-\d\*+ 요양", x))   # 감면사유 칸
        for k in range(i - 1, max(i - 4, -1), -1):
            g = re.match(r"(\D+?) (-?[\d,]+)(?: (-?[\d,]+))?$", L[k].strip())
            if g:
                pay = [int(x.replace(",", "")) for x in g.groups()[1:] if x]
                out.append({"name": g[1], "birth": m[1], "calc": pay[0] > 0, "rest": rest})
                break
            g = re.match(r"(-?[\d,]+) (-?[\d,]+)$", L[k].strip())
            if g and k and k < i - 1:                    # 긴 이름은 금액 줄 위·아래로 나뉨
                out.append({"name": L[k - 1] + "".join(L[k + 1:i]), "birth": m[1], "calc": int(g[1].replace(",", "")) > 0, "rest": rest})
                break
        else:
            raise RuntimeError("건강보험 PDF 이름 줄을 못 읽음")
    return out


def pension(t):
    m = re.search(r"(\d+) 명 당월분 산출인원", t)
    b = t[t.index("가입자 내역"):].split("◎")[0]          # 뒤의 지원금 명단은 같은 사람이 겹쳐 나옴
    out = [{"name": x[1], "birth": x[2], "calc": True} for x in re.finditer(r"(?m)^\d+ (\D+?) (\d{6})-[\d*]{7}", b)]
    if not m or int(m[1]) != len(out):
        raise RuntimeError(f"연금 인원 표기 {m and m[1]} ≠ 읽은 {len(out)}")
    return out


def goyong(f):
    rows = list(openpyxl.load_workbook(f, data_only=True).active.iter_rows(values_only=True))
    h = [re.sub(r"\s", "", str(x or "")) for x in rows[0]]
    ix = {k: h.index(k) for k in ("근로자명", "생년월일", "고용일", "고용종료일")}
    return [{"name": str(r[ix["근로자명"]]).strip(), "birth": dg(r[ix["생년월일"]])[-6:], "enter": dg(r[ix["고용일"]])[:8],
             "leave": dg(r[ix["고용종료일"]])[:8], "calc": True} for r in rows[2:] if str(r[0] or "").strip().isdigit()]


def gongdan(folder):
    fn = {"건강": lambda f: health(pdf_text(f)), "연금": lambda f: pension(pdf_text(f)), "고용": goyong}
    jobs = [(d, k, f) for d in os.listdir(folder) if os.path.isdir(os.path.join(folder, d))
            for k, g in FILES.items() for f in glob.glob(os.path.join(glob.escape(os.path.join(folder, d)), g))]
    out = {}
    for d, k, f in jobs:
        out.setdefault(d, {})[k] = fn[k](f)
    return out


def paid(folder, d):
    """그 달 급여명세서 PDF 의 (이름, 생년월일 6자리) 목록. 파일이 없으면 None."""
    fs = glob.glob(os.path.join(glob.escape(folder), "*", glob.escape(d) + "_*급여명세서*.pdf"))
    if not fs:
        return None
    return [{"name": x[1], "birth": dg(x[2])[-6:]} for f in fs for x in re.finditer(r"사원명: (.+?) 생년월일: ([\d.]+)", pdf_text(f))]


# ── 대조 ──
def age(birth, enter, on):
    """만 나이. 두 자리 연도는 기준일보다 뒤면 1900년대."""
    y = int(birth[:2]); y += 2000 if y <= int(on[2:4]) else 1900
    return int(on[:4]) - y - (on[4:8] < birth[2:6])


def same(a, b):
    if a["birth"] == b["birth"] and max(len(nm(a["name"])), len(nm(b["name"]))) > 4:   # 외국인은 이름 순서·띄어쓰기가 기관마다 다름
        return True
    return a["birth"] == b["birth"] and (nm(a["name"])[:2] == nm(b["name"])[:2] or nm(a["name"]) in nm(b["name"]) or nm(b["name"]) in nm(a["name"]))


def nextday(d):
    """상실일(고용종료일)은 퇴사 다음 날로 적힘."""
    return f"{datetime.datetime.strptime(d, '%Y%m%d') + datetime.timedelta(1):%Y%m%d}" if len(d) == 8 else ""


def judge(emps, ins, ym, boss="", corp=True):
    """한 회사 → [(구분, 보험, 사원, 메모)]. ym='YYYYMM', boss=담당거래처 명단의 대표자 이름."""
    isboss = lambda e: bool(boss) and nm(e["name"])[:3] in nm(boss)
    out, first = [], ym + "01"
    for k, mem in ins.items():
        for e in emps:
            hit = [m for m in mem if same(e, m)]
            on = [m for m in hit if m["calc"] and not (k == "고용" and m["leave"])]
            here = not e["leave"] or e["leave"] >= first
            if here and not hit:
                a = age(e["birth"], e["enter"], first) if len(e["birth"]) == 6 else None
                if e["enter"] > first:
                    g, w = "확인 보류", "이 달 1일 뒤 입사 — 고지는 다음 달부터"
                elif k == "연금" and a is not None and (a >= 60 or a < 18):
                    g, w = "가입 제외 대상", f"만 {a}세 — 국민연금 의무가입 아님"
                elif k == "연금" and any(m.get("rest") and same(e, m) for m in ins.get("건강", [])):
                    g, w = "휴직자", "건강보험이 휴직(보험료 0) — 연금은 납부예외로 보임, 취득 누락 아님"
                elif k == "고용" and isboss(e):
                    g, w = "가입 제외 대상", "대표자 — 고용보험 대상 아님"
                elif k == "고용":
                    g, w = "취득 누락 의심", "공동대표·동거친족·65세 이후 입사면 정상"
                else:
                    g, w = "취득 누락 의심", "다른 직장 가입·의료급여·비상근이면 정상" if k == "건강" else "납부예외·다른 직장이면 확인"
                out.append((g, k, e, w))
            elif here and k != "고용" and not on:
                out.append(("위하고 퇴사일 확인", k, e, "공단은 정산만 있음(상실된 것으로 보임) — 위하고엔 재직"))
            elif e["leave"] and e["leave"] < first and on:
                out.append(("가입 제외 대상", k, e, "개인사업 대표자 — 사업장가입자로 남는 것이 정상") if isboss(e) and not corp else ("상실 누락 의심", k, e, "퇴사했는데 이 달 보험료가 나옴"))
            if k == "고용" and hit:
                m = hit[0]
                if m["enter"] and e["enter"] and m["enter"] != e["enter"]:
                    out.append(("날짜 다름", k, e, f"공단 고용일 {m['enter']}"))
                if m["leave"] and m["leave"] not in (e["leave"], nextday(e["leave"])):
                    out.append(("날짜 다름", k, e, f"공단 고용종료일 {m['leave']}"))
        for m in mem:
            if m["calc"] and not any(same(e, m) for e in emps):
                b = isboss(m) and not corp
                out.append(("가입 제외 대상" if b else "위하고에 없음", k, {"cd": "", "name": m["name"], "birth": m["birth"], "enter": m.get("enter", ""), "leave": m.get("leave", "")}, "개인사업 대표자 — 사원등록에 없어도 정상" if b else "공단엔 있는데 사원등록에 없음"))
    for k in FILES if ins else ():
        if k not in ins:                                  # 사업장 자체가 그 보험에 없음 → 대표자 아닌 재직자만
            for e in emps:
                old = k == "연금" and len(e["birth"]) == 6 and age(e["birth"], e["enter"], first) >= 60
                if (not e["leave"] or e["leave"] >= first) and not isboss(e) and not old:
                    out.append(("사업장 미가입", k, e, "이 보험은 회사 자료가 없음 — 대표·친족이 아니면 성립·취득신고 확인"))
    return out


def build(ym):
    y, m = map(int, ym.split("-")); ymk = f"{y}{m:02d}"
    data = json.load(open(DATA, encoding="utf-8"))
    folder = os.path.join(DESK, f"사회보험_{y}년{m}월"); gd = gongdan(folder)
    more = os.path.join(DESK, f"사회보험추가_{y}년{m}월"); ex = gongdan(more) if os.path.isdir(more) else {}   # 조회명단에 없는 회사(extra_gongdan.py)
    scr = os.path.join(os.path.dirname(DATA), "연금화면.json"); scr = json.load(open(scr, encoding="utf-8")) if os.path.exists(scr) else {}
    nz = {b: n for _, n, b in wn.load_targets(set(range(1, 200)))}
    ws = openpyxl.load_workbook(pc.LIST, data_only=True, read_only=True).active
    boss = {i: (str(r[4] or ""), str(r[1] or "").strip() != "개인") for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1)}
    lines, firms, moves = [], [], []
    for i, name, biz in pc.load_targets(set()):
        if any(x in name for x in EXCLUDE):
            firms.append([i, name, "제외(플레이모도)"] + [None] * 7); continue
        r = data.get(str(i))
        if len(biz) != 10 or not r or "오류" in r:
            firms.append([i, name, "사업자번호 없음" if len(biz) != 10 else (r or {}).get("오류", "안 읽음")] + [None] * 7); continue
        E = r["emp"]; ins = gd.get(nz.get(biz, "\0"), {}); pay = paid(folder, nz[biz]) if ins else None
        add = not ins; ins = ins or ex.get(re.sub(r'[\\/:*?"<>|]', "_", name), {})
        if add and "연금" not in ins and f"{ymk}_{biz}" in scr:   # 공단 보고서(PDF)가 안 뜬 곳은 화면 명단으로
            ins = {**ins, "연금": [{"name": x, "birth": b, "calc": True} for x, b in scr[f"{ymk}_{biz}"]]}
        J = [e for e in E if e["enter"][:4] == str(y)]; L = [e for e in E if e["leave"][:4] == str(y)]
        now = [e for e in E if not e["leave"] or e["leave"] >= ymk + "01"]
        found = judge(E, ins, ymk, boss.get(i, ("", True))[0], boss.get(i, ("", True))[1])
        if add:                                            # 추가 회사는 자료가 없으면 수임이 안 된 것일 수 있어 미가입으로 보지 않는다
            found = [f for f in found if f[0] != "사업장 미가입"]
        lack = [k for k in FILES if k not in ins]
        firms.append([i, name, "사원 없음" if not E else "공단 자료 없음 — 확인 못 함" if len(lack) == 3 else "대조함" + (f" ({'·'.join(lack)} 자료 없음)" if lack else ""),
                      len(now), len(J), len(L)] + [len([1 for x in ins[k] if x["calc"]]) if k in ins else None for k in FILES] + [sum("의심" in f[0] or f[0] == "사업장 미가입" for f in found)])
        lines += [[i, name, g, k, e["cd"], e["name"], e["birth"], e["enter"], e["leave"], "자료 없음" if pay is None else "있음" if any(same(e, q) for q in pay) else "없음", w] for g, k, e, w in found]
        for t, S in (("입사", J), ("퇴사", L)):
            for e in S:
                st = {}
                for k in FILES:
                    h = [x for x in ins.get(k, []) if same(e, x)]
                    st[k] = "자료 없음" if k not in ins else "이 달 보험료 있음" if any(x["calc"] and not x.get("leave") for x in h) else "정산·종료 표시" if h else "명단에 없음"
                moves.append([i, name, t, e["cd"], e["name"], e["birth"], e["enter"], e["leave"], *st.values()])
    return firms, lines, moves


HEAD = {"요약": ["명단", "상호", "상태", "재직", "올해 입사", "올해 퇴사", "건강 가입", "연금 가입", "고용 가입", "확인 건수"],
        "확인할 것": ["명단", "상호", "구분", "보험", "사원코드", "성명", "생년월일", "입사일", "퇴사일", "그 달 급여", "메모"],
        "올해 입퇴사 전체": ["명단", "상호", "입·퇴사", "사원코드", "성명", "생년월일", "입사일", "퇴사일", "건강", "연금", "고용"]}


def save(path, firms, lines, moves):
    order = {"취득 누락 의심": 0, "상실 누락 의심": 1, "날짜 다름": 2, "사업장 미가입": 2.5, "위하고 퇴사일 확인": 3, "위하고에 없음": 4, "확인 보류": 5, "휴직자": 5.5, "가입 제외 대상": 6}
    lines.sort(key=lambda r: (order[r[2]], r[0]))
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    for t, rows in zip(HEAD, (firms, lines, moves)):
        ws = wb.create_sheet(t); ws.append(HEAD[t])
        for r in rows:
            ws.append(r)
            if any("의심" in str(v) for v in r) or (t == "요약" and r[-1]):
                for c in ws[ws.max_row]:
                    c.fill = PatternFill("solid", fgColor="FFFF99")
        for c in ws[1]:
            c.font = Font(bold=True); c.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(44, 3 + max(sum(2 if ord(h) > 127 else 1 for h in str(c.value or "")) for c in col))
        ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
    wb.save(path)
    wb = openpyxl.load_workbook(path)
    for t, rows in zip(HEAD, (firms, lines, moves)):
        back = [[c if c is not None else "" for c in r] for r in wb[t].iter_rows(min_row=2, values_only=True)]
        assert back == [[c if c is not None else "" for c in r] for r in rows], f"재검사: {t} 시트가 다름"


def selftest():
    E = lambda n, b, e, l="": {"cd": "1", "name": n, "birth": b, "enter": e, "leave": l}
    emps = [E("가나다", "800101", "20260301"), E("라마바", "810101", "20250101", "20261031"), E("사아자", "500101", "20260401"),
            E("차카타", "900101", "20261215"), E("파하가", "820101", "20260101")]
    M = lambda n, b, **k: {"name": n, "birth": b, "calc": True, **k}
    got = {(g, k, e["name"]) for g, k, e, _ in judge(emps, {"건강": [M("라마바", "810101"), M("사아자", "500101"), M("없는이", "700101"), M("파하가", "820101")],
           "연금": [M("파하가", "820101")], "고용": [M("파하가", "820101", enter="20260201", leave="")]}, "202612")}
    for x in [("취득 누락 의심", "건강", "가나다"), ("상실 누락 의심", "건강", "라마바"), ("가입 제외 대상", "연금", "사아자"), ("확인 보류", "건강", "차카타"),
              ("위하고에 없음", "건강", "없는이"), ("날짜 다름", "고용", "파하가")]:
        assert x in got, x
    assert not any(n == "파하가" and k == "건강" for _, k, n in got)
    assert not judge([emps[1]], {"건강": [{**M("라마바", "810101"), "calc": False}]}, "202612")   # 정산만 = 상실된 것
    assert not judge([E("가나다", "800101", "20260301", "20261130")], {"고용": [M("가나다", "800101", enter="20260301", leave="20261201")]}, "202612")
    assert [x[0] for x in judge([emps[0]], {"고용": []}, "202612", "가나다")] == ["가입 제외 대상"]
    assert ("사업장 미가입", "고용") in [x[:2] for x in judge([emps[4]], {"건강": [M("파하가", "820101")]}, "202612")]
    assert key("(주) 가나 상사") == key("주식회사 가나상사")
    assert age("050601", "", "20261201") == 21 and age("611202", "", "20261201") == 64
    h = health("홍길동 1,000,000 35,000\n800101-1****** 요양 1 0\n12345 건강 1\n가나다\n2,000,000 70,000\n라마\n900101-2****** 요양 1 0\n임꺽정 0 -9,000\n2026/01~2026/\n700101-1****** 요양 -1 0")
    assert [(x["name"], x["calc"]) for x in h] == [("홍길동", True), ("가나다라마", True), ("임꺽정", False)], h
    h = health("81 건강 0 휴직 0 휴직 0\n가나다 3,000,000 0\n800101-1****** 요양 0 0\n82 건강 1\n파하가 2,000,000 70,000\n820101-1****** 요양 1 0")
    assert [x["rest"] for x in h] == [True, False], h
    assert [x[0] for x in judge([emps[0], emps[4]], {"건강": h, "연금": [], "고용": [M("가나다", "800101", enter="", leave=""), M("파하가", "820101", enter="", leave="")]}, "202612")] == ["휴직자", "취득 누락 의심"]
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym", nargs="?"); ap.add_argument("--read", action="store_true"); ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args(); t0 = time.time()
    if a.selftest: return selftest()
    if a.read: read_all(a.rows)
    if a.ym:
        f, l, mv = build(a.ym)
        path = os.path.join(DESK, f"입퇴사_4대보험신고_점검_{a.ym}_{datetime.date.today():%Y%m%d}.xlsx")
        save(path, f, l, mv)
        from collections import Counter
        for r in f: print(f"[명단 {r[0]}번]", r[2], "재직·입사·퇴사", r[3:6], "건강·연금·고용", r[6:9], "의심", r[9])
        print(dict(Counter((r[2], r[3]) for r in l))); print("저장·재검사 통과:", path)
    print(f"[시간] {time.time() - t0:.0f}초")


if __name__ == "__main__":
    main()
