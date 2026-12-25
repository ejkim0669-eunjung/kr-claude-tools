# -*- coding: utf-8 -*-
"""명령: "원천세 신고" — 법인에게 준 이자(비영업대금 이익) 원천세를 위하고에 반영하고 거래처 엑셀과 대조 (화면지도 섹션 31)
거래처가 보내는 것: 이자상환내역 엑셀(수취인·이자지급일·이자율·세전이자·소득세·지방소득세·합계·세후이자) + 수취 법인 사업자등록증.

  python -I wehago_interest_wht_axtax.py 이자상환내역.xlsx --firm 우드브릿지인베스트먼트 --month 2026-11
      (--selftest = 엑셀 검산 자체점검, 1초. 점검 전체 약 80초)
      ← 점검(읽기만): 엑셀 검산 + 위하고 4화면(소득자등록·이자배당입력·신고서 A80·법인지방 특별징수) 대조
  ... --apply [--biz 수취법인사업자번호 --corpno 법인등록번호 --name 등록증상호]
      ← 빠진/다른 단계만 쓰기(소득자 새로 등록할 때만 --biz·--corpno 필요) → 끝나면 자동 재점검
  ... --apply --close   ← 신고서 마감까지(전자신고 목록에 뜨려면 필요)
  전자신고 파일: python -I wehago_efile_axtax.py --month YYYY-MM --forms 원천 --firms 회사 (비밀번호는 사람)

시간 단축(2026-12-07 손작업 대비): 회사 탭 하나로 4화면('뒤로'→메뉴), 값은 화면 캡처 대신 응답 JSON,
줄 고르기는 마우스 좌표 대신 그리드 API(setCurrent), 코드도움은 열린 창 그리드를 읽어 줄 지정.
shortcut: 수취인이 법인·세율 25%(비영업대금)일 때만. 개인·다른 소득은 멈춤 — 생기면 소득구분·세율 표를 늘린다.
--apply 는 2026-12-23 우드브릿지 12월분으로 실제 확인(1~4단계). --close 는 이 스크립트로는 아직 안 돌려 봄(마감은 wehago_wht_half --close 로 함).
shortcut: --biz/--corpno/--name 은 한 곳분 → 새 소득자가 한 번에 2곳이면 나눠 돌린다.
안전: 로그인·비밀번호 다루지 않음. 신고서 저장본이 있는데 값이 다르면 손조정이 지워질 수 있어 멈춤(사람 확인).
"""
import sys, os, re, time, json, math, argparse, datetime
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_payroll_check_axtax import CDP, DLG, is_login
from wehago_paystmt_sheet_axtax import card_norm
from dohwa_payroll_wehago_axtax import manual_adjust

sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "원천세신고")
G = "Grids.getActiveGrid()"
CODE, RATE, LOCAL = "122", 25, 10        # 비영업대금의 이익, 법인세율 %, 지방 = 법인세의 %
MENU = {"SWET": "menu_8", "SWTA": "menu_3"}


# ---------- 엑셀 ----------
def read_excel(path, ym):
    """시트마다 '수취인' 머리줄을 찾아 그 달 지급 줄만. [(수취인, 날짜, 이자율%, 세전, 소득세, 지방, 합계, 세후)]"""
    out = []
    for ws in openpyxl.load_workbook(path, data_only=True).worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        for h, r in enumerate(rows):
            if r and r[0] == "수취인":
                names = [str(b or a or "").strip() for a, b in zip(r, rows[h + 1] + [None] * len(r))]
                col = {k: names.index(k) for k in ("수취인", "이자지급일", "이자율", "세전이자", "소득세", "지방소득세", "합계", "세후이자")}
                for d in rows[h + 2:]:
                    if d[col["수취인"]] and isinstance(d[col["이자지급일"]], datetime.datetime) \
                            and d[col["이자지급일"]].strftime("%Y-%m") == ym:
                        v = [d[col[k]] for k in col]
                        rate = v[2] * 100 if v[2] < 1 else v[2]
                        out.append((str(v[0]).strip(), v[1], round(rate, 4), *[int(x or 0) for x in v[3:]]))
                break
    return out


def excel_check(rows):
    """거래처 엑셀 검산: 법인세 = 세전×25% (10원 미만 버림), 지방 = 법인세×10% (10원 미만 버림), 합계·세후."""
    bad = []
    for n, d, rt, pre, tax, loc, tot, net in rows:
        want = (math.floor(pre * RATE / 100 / 10) * 10, None)
        want = (want[0], math.floor(want[0] * LOCAL / 100 / 10) * 10)
        for k, a, b in (("소득세(법인세)", tax, want[0]), ("지방소득세", loc, want[1]), ("합계", tot, tax + loc), ("세후이자", net, pre - tot)):
            if a != b:
                bad.append(f"{d:%m-%d} {k}: 엑셀 {len(str(a))}자리 ≠ 계산 {len(str(b))}자리 (차 {len(str(abs(a - b)))}자리)")
    return bad


def selftest():
    d = datetime.datetime(2026, 11, 16)
    ok = ("x", d, 4.6, 12345678, 3086410, 308640, 3395050, 8950628)     # 25%·10% 모두 10원 미만 버림
    assert excel_check([ok]) == [], excel_check([ok])
    assert len(excel_check([ok[:4] + (3086419, 308641, 3395060, 8950618)])) == 2   # 버림 안 한 세액 2칸을 잡아냄
    print("selftest 통과")


# ---------- 위하고 공통 ----------
def dlg(sa):
    return [t.strip().replace("\n", " / ")[:120] for t in sa.locator(DLG).all_inner_texts()]


def ev(sa, js, arg=None):
    return sa.evaluate(js, arg) if arg is not None else sa.evaluate(js)


def grid_rows(sa):
    return ev(sa, f"()=>{G}.getDataProvider().getJsonRows(0,-1)")


def cur(sa):
    return ev(sa, f"()=>{G}.getCurrent().column")


def wait_resp(sa, part, act, timeout=30000):
    with sa.expect_response(lambda r: part in r.url, timeout=timeout) as rr:
        act()
    j = rr.value.json(); sa.wait_for_timeout(1200)
    return j


def open_firm(c, firm):
    main = [p for p in c.pages if p.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1:
        raise SystemExit(f"위하고 메인 탭 {len(main)}개 — 하나여야 함")
    main = main[0]
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(firm); box.press("Enter"); main.wait_for_timeout(3000)
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = [cards.nth(i) for i in range(cards.count())
          if (m := re.match(r"(.*?)\s*\d{3}-\d{2}-\d{5}", re.sub(r"\s+", " ", cards.nth(i).inner_text())))
          and card_norm(m.group(1)) == card_norm(firm)]
    if len(ok) != 1:
        raise SystemExit(f"'{firm}' 맞는 회사 카드 {len(ok)}개 — 멈춤")
    info = {}
    with c.expect_page(timeout=20000) as np:
        ok[0].locator("button.btn_quick", has_text="급여").click()
    sa = np.value
    sa.on("response", lambda r: info.update(r.json()[0] if isinstance(r.json(), list) else r.json())
          if "/sabc0102/companyinfo" in r.url else None)
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        raise SystemExit("SmartA 로그인 화면 — 사람이 로그인")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    sa.info = info
    return sa


def go(sa, scr, first=False):
    """회사 탭 하나로 화면 이동: '뒤로' → 메뉴 화면 → 묶음 → 화면. 노무제공자 안내창은 확인."""
    if not first:
        sa.go_back(); sa.wait_for_timeout(2500)
    grp = MENU[scr[:4]]
    for _ in range(20):                 # 메뉴가 늦게 그려질 때가 있음(2026-12-23)
        if sa.locator(f"a#{grp}:visible").count(): break
        sa.wait_for_timeout(500)
    if not sa.locator(f"a#{grp}:visible").count():
        raise SystemExit(f"{scr}: 메뉴 화면이 아님 — 멈춤")
    sa.locator(f"a#{grp}").click(); sa.wait_for_timeout(1200)
    sa.locator(f"a#{scr}.text_link").click(); sa.wait_for_timeout(4500)
    for _ in range(3):
        d = sa.locator(DLG).filter(has_text="노무제공자")
        if not d.count():
            break
        d.first.locator("button", has_text="확").first.click(); sa.wait_for_timeout(800)
    if scr.lower() not in sa.url.lower() or dlg(sa):
        raise SystemExit(f"{scr} 열기 실패 / 창: {dlg(sa)}")


def set_month(sa, m, scope=None):
    """'2026.' 달 칸(.fake_inputbox)에 월 두 자리 → Tab. scope=창이면 그 안의 칸 전부."""
    root = scope or sa
    boxes = root.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^\d{4}\.")))
    for i in range(boxes.count()):
        boxes.nth(i).click(); sa.keyboard.type(f"{m:02d}", delay=60); sa.keyboard.press("Tab"); sa.wait_for_timeout(400)
    got = boxes.locator(".fakeinput").all_inner_texts()
    if not got or any(not t.endswith(f".{m:02d}") for t in got):
        raise SystemExit(f"달 칸이 {m}월로 안 맞음: {got}")
    sa.wait_for_timeout(1500)
    d = sa.locator(DLG).filter(has_text="소득자 등록")      # Tab 뒤 가끔 빈 줄에서 열림(2026-12-23) → 취소
    if d.count():
        d.locator("button:visible", has_text="취소").click(); sa.wait_for_timeout(800)


def focus_grid(sa, need_field):
    """화면의 그리드(canvas)를 차례로 눌러 need_field 가 있는 그리드에 초점. 좌표는 요소 위치로(배율 무관)."""
    # 오른쪽 표부터: 왼쪽 소득자 표를 먼저 누르면 첫 줄로 선택이 옮겨가 남의 줄에 써짐(2026-12-23 실제 사고)
    for cv in reversed(sa.locator("canvas:visible").all()):
        b = cv.bounding_box()
        if not b or b["width"] < 200:
            continue
        sa.mouse.click(b["x"] + 30, b["y"] + 48); sa.wait_for_timeout(500)
        if need_field.upper() in ev(sa, f"()=>{G}.getDataProvider().getFieldNames()"):
            return
    raise SystemExit(f"{need_field} 칸 그리드를 못 찾음")


def text_cell(sa, col, s):
    """ilove_slip text_cell 복사: 첫 키로 편집칸 열고 지운 뒤 넣고 확인 후 Enter."""
    if cur(sa) != col:
        raise SystemExit(f"{col} 칸이어야 하는데 {cur(sa)} — 멈춤")
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    ev(sa, "()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.type(s, delay=50); sa.wait_for_timeout(300)
    v = re.sub(r"[,\-]", "", ev(sa, "()=>document.activeElement.value") or "")
    if v != s.replace("-", ""):
        raise SystemExit(f"{col} 입력칸 값 확인 실패 — 멈춤")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(900)


def code_help_pick(sa, want, norm=lambda v: str(v).strip()):
    """열린 코드도움 창: 그 창 그리드(이때 활성 그리드)를 읽어 어느 칸이든 norm(값)==want 인 줄 하나로 setCurrent → Enter."""
    sa.wait_for_timeout(1200)
    d = sa.locator(DLG).filter(has_text="코드도움")
    if d.count() != 1:
        raise SystemExit(f"코드도움 창 {d.count()}개: {dlg(sa)}")
    b = d.locator("canvas:visible").first.bounding_box()       # 창 표를 눌러야 활성 그리드가 창 것이 됨(2026-12-23)
    sa.mouse.click(b["x"] + 60, b["y"] + 38); sa.wait_for_timeout(600)
    rows = grid_rows(sa)
    hit = [i for i, r in enumerate(rows) if any(norm(v) == want for v in r.values() if v is not None)]
    if len(hit) != 1:
        raise SystemExit(f"코드도움에서 맞는 줄 {len(hit)}개 — 멈춤")
    ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i}})", hit[0]); sa.wait_for_timeout(400)
    d.locator("button:visible", has_text=re.compile(r"^확인")).click(); sa.wait_for_timeout(1500)
    return rows[hit[0]]


# ---------- 읽기(점검) ----------
def read_all(sa, ym, names, first):
    y, m = map(int, ym.split("-"))
    ymc = f"{y}{m:02d}"
    w = {}
    go(sa, "SWET0101", first=first)
    # 소득자 목록은 화면이 열릴 때 그리드에 채워짐 → 그리드에서 읽는다
    w["소득자"] = [r for r in grid_rows(sa) if card_norm(r.get("nm_krname")) in names]
    go(sa, "SWET0103"); set_month(sa, m)
    j = wait_resp(sa, f"/swet0103/?ym_pay={ymc}", lambda: sa.locator("button:visible", has_text="조회").first.click())
    w["이자배당"] = {}
    for i, r in enumerate(j["grp1"]):
        if card_norm(r.get("nm_krname")) in names:
            sub = wait_resp(sa, "/swet0103/detail/sub/", lambda i=i: ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})", i))
            w["이자배당"][card_norm(r["nm_krname"])] = sub["grp1"]
    go(sa, "SWTA0101")
    w["신고서"] = wht_query(sa, m, keep=True)
    go(sa, "SWET0114"); set_month(sa, m)
    j = wait_resp(sa, f"/swet0114/tab1/?ym_pay={ymc}", lambda: sa.locator("button:visible", has_text="조회").first.click())
    w["특별징수"] = {}
    for i, r in enumerate(j["grp1"]):
        if card_norm(r.get("nm_krname")) in names:
            sub = wait_resp(sa, "/swet0114/tab1/etc/sub/", lambda i=i: ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})", i))
            w["특별징수"][card_norm(r["nm_krname"])] = sub["grp1"]
    return w


def wht_period(sa, m):
    """SWTA0101 기간 4칸(귀속 시작·끝, 지급 시작·끝). 시작을 고르면 끝이 따라옴.
    월 칸의 글자 div 는 높이 0(left 만 믿을 것): 화살표 = left+33, y 189 / 목록 항목 = left+6, 201.6+24×(월-0.5) (CSS px, 2026-12-07 확인)."""
    js = """() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();
        return b.top>170&&b.top<210&&b.width>0}).map(e=>[e.innerText.trim(), e.getBoundingClientRect().left])"""
    want = ["2026", f"{m:02d}"] * 4
    for k in (1, 5, 5):                                # 귀속 시작 월, 지급 시작 월
        v = ev(sa, js)
        if [x[0] for x in v] == want:
            break
        left = v[k][1]
        sa.mouse.click(left + 33, 189); sa.wait_for_timeout(1000)
        sa.mouse.click(left + 6, 201.6 + 24 * (m - 0.5)); sa.wait_for_timeout(800)
    got = [x[0] for x in ev(sa, js)]
    if got != want:
        raise SystemExit(f"신고서 기간이 {m}월로 안 맞음: {got}")


def wht_query(sa, m, keep):
    """조회 → 저장본 창이 뜨면 [확인]=저장본. 저장본 없으면 새 계산. (응답, 저장본여부)"""
    wht_period(sa, m)
    got = []
    h = lambda r: got.append(r) if r.url.split("?")[0].rstrip("/").endswith("swta0101") else None
    sa.on("response", h)
    sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3500)
    d = sa.locator(DLG).filter(has_text="저장된 데이터를 불러오시겠습니까")
    saved = d.count() == 1                            # 저장본(미마감)이면 불러오기 창이 뜸
    if saved:
        got.clear()
        d.get_by_role("button", name="확인" if keep else "취소", exact=True).click(); sa.wait_for_timeout(3500)
    sa.remove_listener("response", h)
    if not got:
        raise SystemExit(f"신고서 조회 응답 없음 / 창: {dlg(sa)}")
    j = got[-1].json()
    close = j["header"].get("yn_close") == "2"         # '2'=마감(2026-12-07 확인). 마감본은 불러오기 창 없이 바로 열림
    return {"saved": saved or close, "close": close, "adj": manual_adjust(j),
            "rows": {x["cd_srctax"]: x for x in j["grp1"] if x.get("num_incompay") or x.get("am_totincom") or x.get("am_incomrtntax")}}


def compare(xl, w, names):
    """[(단계, 결과 '같음'/'다름'/'없음', 설명)]"""
    res = []
    tot = lambda i: sum(r[i] for r in xl)
    for n in names:
        mine = [r for r in xl if card_norm(r[0]) == n]
        reg = [r for r in w["소득자"] if card_norm(r["nm_krname"]) == n]
        if len(reg) != 1:
            res.append(("1.소득자등록", "없음", f"{n} 등록 {len(reg)}명"))
        else:
            r = reg[0]; ok = r["yn_corp"] == "0" and r["cd_income"].strip() == CODE
            res.append(("1.소득자등록", "같음" if ok else "다름", f"{n} 법인={r['yn_corp'] == '0'} 소득구분={r['cd_income'].strip()}"))
        pay = w["이자배당"].get(n)
        if not pay:
            res.append(("2.이자배당입력", "없음", f"{n} 지급 줄 없음"))
        else:
            want = sorted((f"{d:%d}", rt, pre, tax, loc) for _, d, rt, pre, tax, loc, *_ in mine)
            have = sorted((p["dd_pay"], round(p["rt_interest"] or 0, 4), int(p["am_pay"]), int(p["am_corp"]), int(p["am_inhabit"])) for p in pay)
            res.append(("2.이자배당입력", "같음" if want == have and all(p["rt_tax"] == RATE for p in pay) else "다름",
                        f"{n} 줄 엑셀 {len(want)} / 위하고 {len(have)} (지급일·이자율·세전·법인세·지방 비교)"))
        sp = w["특별징수"].get(n)
        if not sp:
            res.append(("4.법인지방 특별징수", "없음", f"{n} 줄 없음"))
        else:
            want = sorted((f"{d:%d}", pre, tax, loc) for _, d, rt, pre, tax, loc, *_ in mine)
            have = sorted((s["str_6"], int(s["mn_1"]), int(s["mn_2"]), int(s["mn_3"])) for s in sp)
            no_place = [s for s in sp if not (s.get("str_11") or "").strip()]
            res.append(("4.법인지방 특별징수", "같음" if want == have and not no_place else "다름",
                        f"{n} 줄 {len(have)}, 납세지 빈 줄 {len(no_place)} ({', '.join(sorted({s.get('str_16') or '' for s in sp}))})"))
    a80 = w["신고서"]["rows"].get("A80", {})
    ok = (int(a80.get("am_totincom") or 0), int(a80.get("am_incomrtntax") or 0)) == (tot(3), tot(4))
    st = "같음" if ok and w["신고서"]["saved"] else ("다름" if a80 else "없음")
    res.append(("3.신고서 A80(법인원천)", st, f"저장본={w['신고서']['saved']} 마감={w['신고서']['close']} "
                f"인원 {a80.get('num_incompay')} / 다른 줄 {sorted(set(w['신고서']['rows']) - {'A80', 'A99'})}"))
    return res


# ---------- 쓰기(--apply) ----------
def do_register(sa, name, biz, corpno):
    if not (biz and corpno):
        raise SystemExit(f"{name} 소득자 등록에 --biz 사업자번호 --corpno 법인등록번호 가 필요 (사업자등록증에서)")
    rows = grid_rows(sa)
    n = len(rows) - 1
    if rows[n].get("nm_krname"):
        raise SystemExit("소득자등록 맨 아래가 빈 줄이 아님 — 멈춤")
    focus_grid(sa, "nm_krname")
    ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})", n); sa.wait_for_timeout(400)
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    ev(sa, "()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(name); sa.keyboard.press("Enter"); sa.wait_for_timeout(900)
    for col in ("yn_resident", "yn_for", "no_social"):
        if cur(sa) != col:
            raise SystemExit(f"{col} 칸이어야 하는데 {cur(sa)}")
        sa.keyboard.press("Enter"); sa.wait_for_timeout(700)
    text_cell(sa, "cd_income", CODE)
    if grid_rows(sa)[n].get("nm_income") != "비영업대금의 이익":
        raise SystemExit("소득구분 122 가 안 들어감")
    sp = sa.locator("span.fakeinput:visible", has_text="1. 개인")
    sp.first.locator("xpath=..").locator("div.fakebutton").first.click(); sa.wait_for_timeout(700)
    sa.locator("a:visible", has_text="0. 법인").first.click(); sa.wait_for_timeout(1000)
    sa.locator("div.fake_inputbox", has=sa.locator("span.fakeinput", has_text="[111]")).first.locator("button.WSC_LUXButton").click()
    code_help_pick(sa, "211")
    if not sa.locator("span.fakeinput:visible", has_text="[211]").count():
        raise SystemExit("소득자구분 211 이 안 들어감")
    row = sa.locator("tr", has=sa.locator("th", has_text="사업자등록번호")).filter(has=sa.locator("input.LSinput")).first
    row.locator("td").first.click(); sa.wait_for_timeout(400)
    sa.keyboard.type(biz, delay=40); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    if ev(sa, "()=>document.activeElement.maxLength") != 13:
        raise SystemExit("사업자번호 뒤 초점이 법인번호 칸이 아님")
    sa.keyboard.type(corpno, delay=40); sa.keyboard.press("Tab"); sa.wait_for_timeout(1500)


def do_interest(sa, name, mine):
    """SWET0103 (그 달 조회된 상태): 새 소득자 줄 → 코드도움으로 수취인 → 과세구분 C → 지급 줄들."""
    focus_grid(sa, "nm_krname")
    rows = grid_rows(sa); n = len(rows) - 1
    if rows[n].get("nm_krname"):
        raise SystemExit("이자배당 맨 아래가 빈 줄이 아님 — 멈춤")
    old = [i for i, r in enumerate(rows) if card_norm(r.get("nm_krname")) == card_norm(name)]
    if old:                                     # 이름 줄만 있고 지급 줄이 없는 경우 → 그 줄에 이어서
        n = old[0]
    else:
        ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})", n); sa.wait_for_timeout(400)
        sa.keyboard.press("F2")
        code_help_pick(sa, card_norm(name), card_norm)
    focus_grid(sa, "nm_krname")
    if card_norm(grid_rows(sa)[n].get("nm_krname")) != card_norm(name):
        raise SystemExit("이자배당 소득자명이 안 들어감 — 멈춤")
    ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})", n); sa.wait_for_timeout(2000)
    do_lines(sa, mine)


def do_lines(sa, mine, overwrite=False):
    """지금 선택된 소득자의 과세구분 C + 지급 줄들. 이미 지급 줄이 있으면 덮어쓰지 않고 멈춤."""
    focus_grid(sa, "am_pay")
    if not overwrite and any(r.get("am_pay") for r in grid_rows(sa)):
        raise SystemExit("선택된 소득자에 이미 지급 줄이 있음 — 덮어쓰지 않고 멈춤")
    focus_grid(sa, "cd_taxtype")
    ev(sa, f"()=>{G}.setCurrent({{dataRow:0, column:'TaxType'}})"); sa.wait_for_timeout(400)
    sa.keyboard.press("F2")
    code_help_pick(sa, "C")
    for d in sa.locator(DLG).all():              # '금융상품코드에 해당하지 않는' 안내 → 확인
        d.locator("button", has_text="확인").first.click(); sa.wait_for_timeout(600)
    focus_grid(sa, "cd_taxtype")
    if (grid_rows(sa)[0].get("cd_taxtype") or "").strip() != "C":
        raise SystemExit(f"과세구분 C 가 안 들어감: {grid_rows(sa)[0].get('cd_taxtype')} — 멈춤")
    focus_grid(sa, "am_pay")
    for k, (_, dt, rt, pre, *_r) in enumerate(mine):
        ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'ym_rvrs'}})", k); sa.wait_for_timeout(400)
        text_cell(sa, "ym_rvrs", f"{dt:%Y%m}"); text_cell(sa, "dd_pay", f"{dt:%d}")
        for _ in range(4):
            if cur(sa) == "am_pay": break
            sa.keyboard.press("Enter"); sa.wait_for_timeout(500)
        text_cell(sa, "am_pay", str(pre)); text_cell(sa, "rt_tax", str(RATE))
        for _ in range(5):
            if cur(sa) == "rt_interest": break
            sa.keyboard.press("Enter"); sa.wait_for_timeout(500)
        text_cell(sa, "rt_interest", f"{rt:g}")


def do_wht(sa, m, close, want):
    """신고서: 저장본이 없거나 비었을 때만(조회만 해도 빈 저장본이 생김) 새 계산 → 부표-법인원천 탭(C75 자동) → 본표 A80 → 저장.
    want = (세전 합, 법인세 합). 저장 직전 화면 A80 이 다르면 저장 안 함."""
    w = wht_query(sa, m, keep=True)
    if not w["saved"] or not (w["rows"] or w["adj"]):
        if w["saved"]:
            go(sa, "SWTA0101"); wht_query(sa, m, keep=False)
        for tab in ("부표-법인원천", "원천징수내역"):
            t = sa.get_by_text(re.compile(rf"^\s*{tab}"), exact=False).locator("visible=true")
            if not t.count():
                raise SystemExit(f"신고서 '{tab}' 탭을 못 찾음")
            t.first.click(); sa.wait_for_timeout(3000)
            if dlg(sa):
                raise SystemExit(f"{tab} 탭에서 창: {dlg(sa)}")
        focus_grid(sa, "am_totincom")
        a80 = [x for x in grid_rows(sa) if x.get("cd_srctax") == "A80"]
        if len(a80) != 1 or (int(a80[0].get("am_totincom") or 0), int(a80[0].get("am_incomrtntax") or 0)) != want:
            raise SystemExit("화면 A80 이 엑셀 합계와 다름 — 저장 안 함")
        sa.locator("button:visible", has_text="저장").first.click(); sa.wait_for_timeout(1500)
        d = sa.locator(DLG).filter(has_text="저장 하시겠습니까")
        if d.count() != 1:
            raise SystemExit(f"저장 확인창 없음: {dlg(sa)}")
        d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(3000)
    if close and not sa.get_by_role("button", name="마감해제", exact=True).count():
        sa.get_by_role("button", name="마감", exact=True).click(); sa.wait_for_timeout(2000)
        d = sa.locator(DLG).filter(has_text="원천징수 신고")
        d.get_by_role("button", name="확인", exact=True).first.click(); sa.wait_for_timeout(4000)
        if not sa.get_by_role("button", name="마감해제", exact=True).count():
            raise SystemExit(f"신고서 마감 확인 실패: {dlg(sa)}")


def do_local(sa, m, names, info):
    """특별징수: 이자배당자료불러오기(그 달) → 줄마다 납세지 = 회사 관할(companyinfo 주소 앞 두 마디)."""
    b = sa.locator("button:visible", has_text="불러오기").first.bounding_box()
    sa.mouse.click(b["x"] + b["width"] + 8, b["y"] + b["height"] / 2); sa.wait_for_timeout(800)
    sa.locator("li:visible, a:visible").filter(has_text="이자배당자료불러오기").last.click(); sa.wait_for_timeout(2000)
    d = sa.locator(DLG).filter(has_text="이자배당자료 불러오기")
    set_month(sa, m, scope=d)
    d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(1500)
    sa.locator(DLG).filter(has_text="불러오시겠습니까").get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(4000)
    sa.locator(DLG).filter(has_text="완료").get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(2000)
    place = " ".join((info.get("add_com1") or "").split()[:2])          # 예: '서울특별시 강남구'
    if len(place.split()) != 2:
        raise SystemExit("회사 주소에서 납세지(시·구)를 못 읽음")
    focus_grid(sa, "nm_krname")
    for i, r in enumerate(grid_rows(sa)):
        if card_norm(r.get("nm_krname")) not in names:
            continue
        focus_grid(sa, "nm_krname")
        ev(sa, f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})", i); sa.wait_for_timeout(2500)
        focus_grid(sa, "str_11")
        for k, s in enumerate(grid_rows(sa)):
            if not s.get("mn_1") or (s.get("str_11") or "").strip():
                continue
            ev(sa, f"(k)=>{G}.setCurrent({{dataRow:k, column:'str_11'}})", k); sa.wait_for_timeout(400)
            sa.keyboard.press("F2")
            code_help_pick(sa, place, lambda v: " ".join(str(v).split()))
        ev(sa, f"()=>{G}.setCurrent({{dataRow:{G}.getDataProvider().getRowCount()-1, column:'str_7'}})"); sa.wait_for_timeout(2000)


# ---------- 실행 ----------
def main():
    if "--selftest" in sys.argv:
        return selftest()
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx"); ap.add_argument("--firm", required=True); ap.add_argument("--month", required=True)
    ap.add_argument("--apply", action="store_true"); ap.add_argument("--close", action="store_true")
    ap.add_argument("--biz"); ap.add_argument("--corpno"); ap.add_argument("--name", help="새 소득자 정식 상호(등록증)")
    a = ap.parse_args()
    if not re.fullmatch(r"\d{4}-\d{2}", a.month): ap.error("--month 는 YYYY-MM")
    m = int(a.month[5:])
    t0 = time.time()
    out = os.path.join(OUT, datetime.datetime.now().strftime("%Y%m%d_%H%M%S")); os.makedirs(out)
    fh = open(os.path.join(out, "결과.txt"), "w", encoding="utf-8")
    def log(s, secret=None):          # 화면엔 자릿수만, 파일엔 전체 (금액 채팅 금지 규칙)
        print(s, flush=True); fh.write((secret or s) + "\n"); fh.flush()

    xl = read_excel(a.xlsx, a.month)
    if not xl:
        raise SystemExit(f"엑셀에 {a.month} 지급 줄이 없음")
    names = sorted({card_norm(r[0]) for r in xl})
    log(f"원천세 신고 {'(apply)' if a.apply else '(점검)'} {a.firm} {a.month} — 엑셀 {len(xl)}줄 수취인 {len(names)}")
    for r in xl:
        log(f"  엑셀 {r[1]:%m-%d} 이자율 {r[2]:g}% 세전 {len(str(r[3]))}자리 법인세 {len(str(r[4]))}자리 지방 {len(str(r[5]))}자리",
            f"  엑셀 {r[0]} {r[1]:%Y-%m-%d} {r[2]:g}% 세전 {r[3]} 법인세 {r[4]} 지방 {r[5]} 합계 {r[6]} 세후 {r[7]}")
        if abs(r[4] / r[3] * 100 - RATE) > 0.01:
            raise SystemExit(f"세율이 {RATE}%가 아님 — 법인 비영업대금 외 소득은 아직 미지원, 멈춤")
    bad = excel_check(xl)
    log("[엑셀 검산] " + ("통과(법인세 25%·지방 10% 10원 미만 버림·합계·세후)" if not bad else "다름"))
    for b in bad: log("  " + b)

    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        sa = open_firm(c, a.firm)
        try:
            w = read_all(sa, a.month, names, first=True)
            res = compare(xl, w, names)
            if a.apply:
                st = {(k[0], n): s for n in names for k, s, d in res if card_norm(d.split()[0]) == n or k[0] == "3"}
                bad_now = [d for k, s, d in res if s == "다름" and k[0] in "12"]
                if bad_now:
                    raise SystemExit(f"이미 있는데 엑셀과 다른 단계 — 덮어쓰지 않고 멈춤(사람 확인): {bad_now}")
                wrote = False
                for n in names:
                    mine = [r for r in xl if card_norm(r[0]) == n]
                    if st[("1", n)] == "없음":
                        log(f"[쓰기] 1.소득자등록 {n}"); go(sa, "SWET0101")
                        if a.name and card_norm(a.name) != n:
                            raise SystemExit(f"--name 이 엑셀 수취인 {n} 과 다름 — 멈춤")
                        do_register(sa, a.name or mine[0][0], a.biz, a.corpno); wrote = True
                    if st[("2", n)] == "없음":
                        log(f"[쓰기] 2.이자배당입력 {n}"); go(sa, "SWET0103"); set_month(sa, m)
                        sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3000)
                        do_interest(sa, mine[0][0], mine); wrote = True
                s3 = [s for k, s, _ in res if k[0] == "3"][0]
                if s3 != "같음" and w["신고서"]["saved"] and (w["신고서"]["rows"] or w["신고서"]["adj"] or w["신고서"]["close"]):
                    raise SystemExit("신고서 저장본이 있는데 A80 이 엑셀과 다름 — 다시 계산하면 손조정이 지워질 수 있어 멈춤(사람 확인)")
                if s3 != "같음" or (a.close and not w["신고서"]["close"]):
                    log("[쓰기] 3.신고서 저장" + (" + 마감" if a.close else "")); go(sa, "SWTA0101"); do_wht(sa, m, a.close, (sum(r[3] for r in xl), sum(r[4] for r in xl))); wrote = True
                if any(k[0] == "4" and s != "같음" for k, s, _ in res):
                    log("[쓰기] 4.법인지방 특별징수 이자배당자료불러오기 + 납세지"); go(sa, "SWET0114"); set_month(sa, m)
                    sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3000)
                    do_local(sa, m, names, sa.info); wrote = True
                if wrote:
                    log("[재점검] 탭을 새로 열어 저장본으로 다시 읽음")
                    sa.close(); sa = open_firm(c, a.firm)
                    w = read_all(sa, a.month, names, first=True)
                    res = compare(xl, w, names)
        except BaseException:
            sa.screenshot(path=os.path.join(out, "멈춤.png")); raise
        finally:
            sa.close()
    log("[위하고 대조]")
    for k, s, d in res:
        log(f"  {'✓' if s == '같음' else '✗'} {k}: {s} — {d}")
    log(f"신고서 마감: {'됨' if w['신고서']['close'] else '안 됨'} (전자신고 목록에 뜨려면 마감 필요)")
    log(f"끝 {time.time() - t0:.0f}초 → {out}")
    sys.exit(0 if all(s == "같음" for _, s, _ in res) and not bad else 1)


if __name__ == "__main__":
    main()
