# -*- coding: utf-8 -*-
"""도화구조 월 급여 — 보내준 파일 ↔ 위하고 전체 대조 (읽기만. 위하고에 쓰는 동작 없음, Esc 금지).
  ① 급여자료입력(SWSA0101) 지급일 두 줄(2.급여+상여 / 5.추급)을 '엑셀 내려받기' → 급여대장·특근 파일과 사람별·항목별 대조
  ② 은행 이체 파일(있으면) 사람별 이체액 = 위하고 차인지급액(본급여+추급)
  ③ 원천징수이행상황신고서(SWTA0101) 저장본: A01 인원·소득세·총지급(= 지급 − 미제출비과세), A40 기타소득, A99 합계
  ④ 주민세 종업원분(SWBU0119): 총급여·비과세·과세급여·세액(과세급여×0.5%, 10원 미만 절사)·인원
결과: 급여 파일 폴더에 도화구조_YYYY-MM_위하고대조.xlsx (사람별 줄). 채팅용 출력은 건수·자릿수만.
사용: python -I dohwa_payroll_check_axtax.py 급여.xlsx 특근.xls --month 2026-11 --day 25 [--bank 은행.xlsx] [--etc 2] [--research 4]
"""
import sys, os, re, time, shutil, argparse, tempfile, datetime, warnings
import openpyxl
from playwright.sync_api import sync_playwright

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
from dohwa_payroll_upload_axtax import read_pay, read_extra, nm, n, PAY_MAP, DED_MAP
from wehago_paystmt_sheet_axtax import open_screen, paydays, DRAG, card_norm
from wehago_payroll_check_axtax import CDP, close_popups

DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
FIRM = "도화구조"
RUNS = {"2": "본급여(2.급여+상여)", "5": "특근(5.추급)"}


def digits(v):
    return f"{len(str(abs(int(v))))}자리" if v else "0"


def bare(name):
    return nm(re.sub(r"\(.*?\)", "", str(name or "")))


def read_down(path):
    """위하고 내려받기(제목 2줄) → {이름: {항목: 금액}} — 같은 이름 열(근속수당 2개)은 더함. 합계 줄 뺌."""
    ws = openpyxl.load_workbook(path, data_only=True).active
    cols = {}
    for c in range(1, ws.max_column + 1):
        k = ws.cell(2, c).value or ws.cell(1, c).value
        if k:
            cols.setdefault(str(k).strip(), []).append(c)
    out = {}
    for r in range(3, ws.max_row + 1):
        code, name = ws.cell(r, 1).value, ws.cell(r, 2).value
        if code in (None, "합계") or not name:
            continue
        out[nm(name)] = {k: sum(n(ws.cell(r, c).value) for c in cc) for k, cc in cols.items() if k not in ("사원코드", "사원명", "부서", "직급", "직종")}
        out[nm(name)]["_code"] = str(code)
    return out


MARK = {"SWSA0101": "귀속연월", "SWYM0101": "정산년월", "SWTA0101": "원천징수내역", "SWBU0119": "종업원분 주민세"}   # 그 화면에만 보이는 글자(제목은 글자 요소가 아님)


def nav(sa, screen):
    """같은 SmartA 탭에서 주소 해시의 화면 ID 만 바꿔 옮김(탭 새로 여는 것보다 화면당 ~15초 빠름, 2026-12-06 잼).
    모두 humanresource 아래 화면. 옮긴 뒤 화면 제목 글자로 확인. 왼쪽 메뉴는 SWSA0101 에 들어가면 접혀서 못 씀."""
    sa.evaluate("u => { location.href = u }", re.sub(r"/SW[A-Z]{2}\d{4}\?", f"/{screen}?", sa.url))
    sa.wait_for_timeout(5000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    if screen == "SWSA0101":
        bad = close_popups(sa)
        if bad:
            raise SystemExit(f"모르는 창: {bad}")
    if screen not in sa.url or MARK[screen] not in sa.evaluate("document.body.innerText"):
        raise SystemExit(f"{screen} 화면으로 못 옮김 — 멈춤")


def download_run(sa, y, m, day, fg, tmp):
    """(SWSA0101 화면에서) 귀속 m월 → 지급일 창에서 (지급일, 구분 fg) 줄 하나 → 조회 → 엑셀 내려받기. (파일, 조회응답).
    day=None 이면 그 달 구분 fg 줄이 하나일 때 그 지급일을 쓴다 — 전표 날짜 ≠ 지급일인 회사(아리씨엠, 2026-12-09).
    day='YYYYMMDD'(8자리 글자)면 그 날짜 그대로 — 귀속 다음 달 지급(태이재, 2026-12-10)."""
    d, days = paydays(sa, y, m)
    if d is None:
        raise SystemExit(days)
    cand = [i for i, x in enumerate(days) if str(x.get("fg_pay")) == fg]
    if day is None:
        if len(cand) != 1:
            raise SystemExit(f"{y}-{m:02d} 구분 {fg} 줄 {len(cand)}개 — 지급일을 사람이 정해야 함(--pay-day)")
        idx = cand
        day = re.sub(r"\D", "", str(days[cand[0]].get("dt_pay")))[:8]
    else:
        want = day if isinstance(day, str) and len(day) == 8 else f"{y}{m:02d}{day:02d}"
        idx = [i for i in cand if re.sub(r"\D", "", str(days[i].get("dt_pay")))[:8] == want]
        if len(idx) != 1:
            raise SystemExit(f"지급일 {want} 구분 {fg} 줄 {len(idx)}개 — 멈춤")
    dpr = sa.evaluate("devicePixelRatio"); box = d.locator("canvas").first.bounding_box()
    sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (idx[0] + 0.5)) / dpr); sa.wait_for_timeout(500)
    d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
    with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
        sa.get_by_role("button", name="조회", exact=True).click()
    sa.wait_for_timeout(2000)
    got = [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]]
    pd = day if isinstance(day, str) else f"{y}{m:02d}{day:02d}"
    if got[0] != f"{y}.{m:02d}" or not got[1].startswith(fg + ".") or got[2] != f"{pd[:4]}.{pd[4:6]}.{pd[6:8]}":
        raise SystemExit(f"화면 조건이 다름: {got}")
    j = rr.value.json()
    sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
    # 화면이 만드는 엑셀 blob 을 잡아 둔다 — 크롬 내려받기 임시파일은 여러 달 연속일 때 가끔 사라짐(ENOENT, 2026-12-07)
    sa.evaluate("""() => { window.__axBlob = null; if (!window.__axHook) { window.__axHook = 1; const o = URL.createObjectURL;
        URL.createObjectURL = function (b) { if (b instanceof Blob) window.__axBlob = b; return o.apply(this, arguments); }; } }""")
    with sa.expect_download(timeout=30000) as dl:
        sa.locator("li", has_text="엑셀 내려받기").last.click()
    dst = os.path.join(tmp, f"run{fg}" + os.path.splitext(dl.value.suggested_filename)[1])
    b64 = sa.evaluate("""async () => { const b = window.__axBlob; if (!b) return null;
        const u = new Uint8Array(await b.arrayBuffer()); let s = ''; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return btoa(s); }""")
    if b64:
        import base64
        with open(dst, "wb") as f:
            f.write(base64.b64decode(b64))
    else:   # blob 을 못 잡으면 예전 방식
        bad = dl.value.failure()
        if bad:
            raise SystemExit(f"엑셀 내려받기 실패: {bad}")
        shutil.copyfile(str(dl.value.path()), dst)
    return dst, j


def wht_period(sa, m):
    """SWTA0101 기간 칸 4개를 m월로(이미 m월이면 그대로). 화면지도 27 — 화살표 뷰포트 좌표(dpr 1.25)."""
    mm = f"{m:02d}"
    vals = lambda: sa.evaluate("""() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<210&&b.width>0}).map(e=>e.innerText.trim())""")
    if [v for v in vals() if v.isdigit() and len(v) == 2] != [mm] * 4:
        for x, yy in [(202, 189), (355, 189), (574, 189), (728, 189)]:
            sa.mouse.click(x, yy); sa.wait_for_timeout(800)
            pos = sa.evaluate(r"""([x, t]) => [...document.querySelectorAll('div')].filter(e => { const b = e.getBoundingClientRect();
                return b.width > 0 && b.top > 195 && e.children.length == 0 && (e.innerText||'').trim() == t && Math.abs(b.left - (x - 40)) < 60; })
                .map(e => { const b = e.getBoundingClientRect(); return [b.left + b.width/2, b.top + b.height/2]; })""", [x, mm])
            if len(pos) != 1:
                raise SystemExit(f"신고서 기간 {mm}월 항목 {len(pos)}개")
            sa.mouse.click(*pos[0]); sa.wait_for_timeout(700)
    if [v for v in vals() if v.isdigit() and len(v) == 2] != [mm] * 4:
        raise SystemExit(f"신고서 기간이 {mm}월로 안 맞음: {vals()}")


def wht_rows(j):
    return {x["cd_srctax"]: (int(x["num_incompay"] or 0), int(x["am_totincom"] or 0), int(x["am_incomrtntax"] or 0))
            for x in j["grp1"] if x.get("num_incompay") or x.get("am_totincom") or x.get("am_incomrtntax")}


def wht_query(sa, m, button):
    """SWTA0101 조회 → 저장본 창에서 button('확인'=저장본 불러오기, '취소'=새로불러오기=다시 계산·저장) → 응답 json."""
    wht_period(sa, m)
    sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3000)
    d = sa.locator(DLG).filter(has_text="저장된 데이터를 불러오시겠습니까")
    if d.count() != 1:
        raise SystemExit("신고서 저장본 없음(저장본 불러오기 창이 안 뜸) — 작성 안 된 것, 사람 확인")
    with sa.expect_response(lambda r: r.url.split("?")[0].rstrip("/").endswith("swta0101"), timeout=30000) as rr:
        d.get_by_role("button", name=button, exact=True).click()
    sa.wait_for_timeout(3000)
    rest = [t[:120].replace("\n", " / ") for t in sa.locator(DLG).all_inner_texts()]
    if rest:
        raise SystemExit(f"신고서 조회 뒤 창: {rest}")
    return rr.value.json()


def read_wht(sa, m):
    """SWTA0101 저장본 → {코드: (인원, 총지급, 소득세)}."""
    return wht_rows(wht_query(sa, m, "확인"))


def read_mid(sa, y, m):
    """SWYM0101 '중도' 탭 조회(줄은 안 누름 — 누르면 정산 자료 생길 수 있음) → 정산월 = m월 이고 완료(fg_close=1)인 사원코드 목록. 화면지도 28."""
    got = []
    h = lambda r: got.append(r) if "/swym0101/emplist/search" in r.url.lower() else None   # 탭 클릭·조회 둘 다 search 를 부름
    sa.on("response", h)
    try:
        sa.get_by_text("중도", exact=True).first.click(); sa.wait_for_timeout(3000)
        got.clear()
        sa.get_by_role("button", name="조회", exact=True).click()
        for _ in range(20):
            sa.wait_for_timeout(1000)
            if got:
                break
        sa.wait_for_timeout(1500)
    finally:
        sa.remove_listener("response", h)
    if not got:
        raise SystemExit("중도정산 목록 응답 없음 — 멈춤")
    j = got[-1].json()
    rows = j if isinstance(j, list) else next((v for v in j.values() if isinstance(v, list)), [])
    mine = [x for x in rows if str(x.get("ym_settle")) == f"{y}{m:02d}"]
    if any(str(x.get("fg_close")) != "1" for x in mine):
        raise SystemExit("이 달 중도정산 중 완료 안 된 사원 있음 — 사람 확인")
    return [str(x.get("cd_emp")) for x in mine]


def read_jumin(sa, y, m):
    """SWBU0119 로 옮기며 오는 tab1 응답 left 의 ym_report 순서로 줄 위치 계산 → 클릭 → detail right[0]."""
    tab1 = []
    h = lambda r: tab1.append(r) if "/swbu0119/tab1/" in r.url else None
    sa.on("response", h)
    try:
        nav(sa, "SWBU0119")
    finally:
        sa.remove_listener("response", h)
    left = tab1[-1].json().get("left") if tab1 else None
    idx = [i for i, x in enumerate(left or []) if str(x.get("ym_report")) == f"{y}{m:02d}"]
    if len(idx) != 1:
        raise SystemExit(f"주민세 {y}-{m:02d} 줄 {len(idx)}개 — 작성 안 됐거나 목록을 못 읽음")
    dpr = sa.evaluate("devicePixelRatio"); box = sa.locator("canvas:visible").first.bounding_box()
    with sa.expect_response(lambda r: "swbu0119" in r.url.lower() and "detail" in r.url, timeout=15000) as rr:
        sa.mouse.click(box["x"] + 80, box["y"] + (35 + 35 * (idx[0] + 0.5)) / dpr)   # 제목·줄 높이 35px(dpr 전)
    sa.wait_for_timeout(1500)
    right = rr.value.json().get("right") or []
    if len(right) != 1 or str(right[0].get("ym_report")) != f"{y}{m:02d}":
        raise SystemExit(f"주민세 상세가 {y}{m:02d} 줄이 아님")
    return right[0]


def read_all(c, main_pg, y, m, day, tmp):
    """탭 하나: 급여(2) → 중도정산 → 급여(5) → 신고서 → 주민세. 같은 화면 연속 조회 사이 2~5초 쉼(nav 5초 포함)."""
    sa, why = open_screen(c, main_pg, FIRM, FIRM)    # 회사명 검사 포함, SWSA0101 에서 시작
    if not sa:
        raise SystemExit(why)
    w, q, t = {}, {}, {}
    try:
        t0 = time.time()
        f, q["2"] = download_run(sa, y, m, day, "2", tmp); w["2"] = read_down(f); t["급여(2)"] = time.time() - t0
        nav(sa, "SWYM0101"); mid = read_mid(sa, y, m); t["중도정산"] = time.time() - t0 - sum(t.values())
        nav(sa, "SWSA0101")      # 다른 화면을 거쳐 와야 구분이 빈칸으로 돌아와 지급일 창을 다시 쓸 수 있음
        f, q["5"] = download_run(sa, y, m, day, "5", tmp); w["5"] = read_down(f); t["급여(5)"] = time.time() - t0 - sum(t.values())
        nav(sa, "SWTA0101"); wht = read_wht(sa, m); t["신고서"] = time.time() - t0 - sum(t.values())
        jm = read_jumin(sa, y, m); t["주민세"] = time.time() - t0 - sum(t.values())
    finally:
        sa.close()
    print("걸린 시간(초):", {k: round(v) for k, v in t.items()}, "합", round(sum(t.values())))
    return w, q, mid, wht, jm



def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pay"); ap.add_argument("extra")
    ap.add_argument("--month", required=True); ap.add_argument("--day", type=int, required=True)
    ap.add_argument("--bank"); ap.add_argument("--etc", type=int, help="메일의 기타소득자 수")
    ap.add_argument("--research", type=int, help="메일의 연구직원 수")
    a = ap.parse_args()
    y, m = map(int, a.month.split("-"))
    tmp = tempfile.mkdtemp()
    rep = []   # (구분, 사원코드, 이름, 항목, 원본, 위하고, 결과)
    bad = {}

    def put(kind, code, name, item, src, wh):
        ok = src == wh
        rep.append((kind, code, name, item, src, wh, "같음" if ok else "다름"))
        if not ok:
            bad[kind] = bad.get(kind, 0) + 1

    people = read_pay(a.pay)
    ext, ext_total = read_extra(a.extra, tmp)

    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_pg = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
        w, q, mid, wht, jm = read_all(c, main_pg, y, m, a.day, tmp)

    # ① 본급여: 사람별·항목별
    W2, W5 = w["2"], w["5"]
    for pp in people:
        g = W2.get(pp["name"])
        if g is None:
            put("본급여", "", pp["name"], "위하고에 사람 없음", 1, 0); continue
        for k in list(PAY_MAP.values()) + list(DED_MAP.values()):
            put("본급여", g["_code"], pp["name"], k, pp["pay"].get(k, pp["ded"].get(k, 0)), g.get(k, 0))
        for k, t in (("지급액계", "지급"), ("공제액계", "공제"), ("차인지급액", "차인")):
            put("본급여", g["_code"], pp["name"], k, pp["tot"][t], g.get(k, 0))
    src_names = {pp["name"] for pp in people}
    for name, g in W2.items():
        if name not in src_names and g.get("지급액계"):
            put("본급여", g["_code"], name, "급여대장에 없는데 위하고에 지급", 0, g["지급액계"])
    # 특근
    ext_names = {e["name"] for e in ext}
    for e in ext:
        g = W5.get(e["name"], {})
        put("특근", g.get("_code", ""), e["name"], "특근수당", e["amt"], g.get("특근수당", 0))
        put("특근", g.get("_code", ""), e["name"], "공제액계(0이어야)", 0, g.get("공제액계", 0))
    for name, g in W5.items():
        if name not in ext_names and g.get("지급액계"):
            put("특근", g["_code"], name, "특근 파일에 없는데 위하고에 지급", 0, g["지급액계"])
    put("특근", "", "합계", "특근 파일 합계줄", ext_total, sum(e["amt"] for e in ext))

    # ② 은행 이체
    if a.bank:
        ws = openpyxl.load_workbook(a.bank, data_only=True).worksheets[0]
        bank = {}
        for r in ws.iter_rows(min_row=1, values_only=True):
            if r[1] and isinstance(r[3], (int, float)):
                bank[bare(r[1])] = bank.get(bare(r[1]), 0) + n(r[3])
        # 2026-11: 은행 파일은 본급여 차인만(특근은 따로 이체) — 본급여 차인과 같거나, 본+추급 합과 같으면 통과
        for k in sorted(set(bank) | {k for k, g in W2.items() if g.get("차인지급액")}):
            main_amt = W2.get(k, {}).get("차인지급액", 0)
            both = main_amt + W5.get(k, {}).get("차인지급액", 0)
            code = (W2.get(k) or W5.get(k) or {}).get("_code", "")
            if bank.get(k, 0) == both and both != main_amt:
                rep.append(("은행이체", code, k, "이체액 = 본급여+특근 차인", bank[k], both, "같음"))
            else:
                put("은행이체", code, k, "이체액 = 본급여 차인(특근 따로)", bank.get(k, 0), main_amt)

    # ③ 신고서
    tot_pay = sum(g.get("지급액계", 0) for W in w.values() for g in W.values())
    tot_tax = sum(g.get("소득세", 0) for W in w.values() for g in W.values())
    heads = len({k for W in w.values() for k, g in W.items() if g.get("지급액계")})
    unsub = sum(round(float(x.get("am_tax") or 0)) for j in q.values() for x in j.get("data_3", []) if str(x.get("fg_payrecord")) == "1")
    taxfree = sum(round(float(x.get("am_tax") or 0)) for j in q.values() for x in j.get("data_3", []) if str(x.get("fg_tax")) == "2")
    a01 = wht.get("A01", (0, 0, 0))
    put("신고서", "A01", "", "인원", heads, a01[0])
    put("신고서", "A01", "", "총지급(지급 − 미제출비과세)", tot_pay - unsub, a01[1])
    put("신고서", "A01", "", "소득세(급여대장+특근)", sum(pp["ded"].get("소득세", 0) for pp in people), a01[2])
    put("신고서", "A01", "", "소득세(위하고 급여)", tot_tax, a01[2])
    a40 = wht.get("A40", (0, 0, 0))
    if a.etc is not None:
        put("신고서", "A40", "", "기타소득 인원(메일)", a.etc, a40[0])
    put("신고서", "A40", "", "소득세 = 총지급×40%×20%", a40[1] * 4 // 10 * 2 // 10, a40[2])
    a99 = wht.get("A99", (0, 0, 0))
    # 중도퇴사: SWYM0101 에 이 달 정산(완료) 사원이 있으면 신고서 A02 인원과 같아야, A10 인원 = A01 + A02
    put("신고서", "A02", "", f"중도퇴사 인원 = 위하고 {y}.{m:02d} 중도정산 사원", len(mid), wht.get("A02", (0,))[0])
    put("신고서", "A10", "", "인원 = A01+A02", a01[0] + wht.get("A02", (0,))[0], wht.get("A10", (0,))[0])
    others = [k for k in wht if k not in ("A01", "A02", "A10", "A40", "A99") and not k.startswith("A4") and not k.startswith("A5")]
    put("신고서", "A99", "", "인원 = A10+A40", wht.get("A10", (0,))[0] + a40[0], a99[0])
    put("신고서", "A99", "", "소득세 = A10+A40", wht.get("A10", (0, 0, 0))[2] + a40[2], a99[2])
    if others:
        put("신고서", ",".join(others), "", "다른 줄 있음 — 사람 확인", 0, 1)

    # ④ 주민세
    ti = lambda k: int(float(jm.get(k) or 0))
    put("주민세", "", "", "총급여 = 위하고 지급 합", tot_pay, ti("total_allowance"))
    put("주민세", "", "", "비과세 = 위하고 비과세 합", taxfree, ti("am_taxfreepay"))
    put("주민세", "", "", "과세급여 = 총급여 − 비과세", ti("total_allowance") - ti("am_taxfreepay"), ti("am_taxpay"))
    put("주민세", "", "", "세액 = 과세급여×0.5% (10원 미만 절사)", ti("am_taxpay") * 5 // 1000 // 10 * 10, ti("am_emp"))
    put("주민세", "", "", "인원", heads, ti("cnt_emp"))

    # 메일 확인 거리 (원본 기준)
    rnd = [pp["name"] for pp in people if pp["pay"].get("연구개발비")]
    if a.research is not None:
        put("메일", "", ", ".join(rnd), "연구개발비 받는 사람 수 = 메일 연구직원 수", a.research, len(rnd))
    nopay = [k for k, g in W2.items() if not g.get("지급액계") and not W5.get(k, {}).get("지급액계")]
    rep.append(("메일", "", ", ".join(nopay), "위하고 사원 중 이번 달 지급 0 (휴직·퇴사 확인)", len(nopay), "", "참고"))

    # 저장
    out = os.path.join(os.path.dirname(os.path.abspath(a.pay)), f"{FIRM}_{a.month}_위하고대조.xlsx")
    if os.path.exists(out):
        out = out.replace(".xlsx", datetime.datetime.now().strftime("_%H%M%S.xlsx"))
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "대조"
    ws.append(["구분", "사원코드", "이름", "항목", "원본·계산", "위하고", "결과"])
    for r in sorted(rep, key=lambda r: r[6] == "같음"):
        ws.append(list(r))
    tmpx = os.path.join(tmp, "rep.xlsx"); wb.save(tmpx)       # '[ ]' 든 폴더 → 임시에 만들고 복사
    import shutil; shutil.copyfile(tmpx, out)
    back = openpyxl.load_workbook(out).active
    assert back.max_row == len(rep) + 1, "저장본 줄 수 다름"

    kinds = ["본급여", "특근", "은행이체", "신고서", "주민세", "메일"]
    for k in kinds:
        rows = [r for r in rep if r[0] == k]
        if rows:
            print(f"[{k}] {len(rows)}칸 중 다름 {bad.get(k, 0)}")
    print(f"사람 수: 급여대장 {len(people)} / 위하고 본급여 지급 {sum(1 for g in W2.values() if g.get('지급액계'))}, "
          f"특근 파일 {len(ext)} / 위하고 추급 지급 {sum(1 for g in W5.values() if g.get('지급액계'))}, 신고서 A01 {a01[0]}, A40 {a40[0]}, A99 {a99[0]}")
    print(f"연구개발비 받는 사람 {len(rnd)}명, 위하고 이번 달 지급 0 인 사원 {len(nopay)}명")
    print("결과 파일:", out, "(재검사 통과)")
    print("전체:", "전부 같음" if not bad else f"다름 {sum(bad.values())}칸 — 파일에서 '다름' 줄 확인")


def _selftest():
    assert bare(" 이 재훈(조경) ") == "이재훈" and digits(12345) == "5자리" and digits(0) == "0"
    assert 99_870_000 * 5 // 1000 // 10 * 10 == 499_350


if __name__ == "__main__":
    _selftest()
    main()
