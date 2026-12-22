# -*- coding: utf-8 -*-
"""명령: "연말정산 및 지급명세서 비교" (2026-12-03 사용자 지정, CLAUDE.md·메모리·화면지도 섹션 17)
연말정산 및 지급명세서 비교표 — 위하고 SmartA 급여자료입력(SWSA0101) 귀속월 합계를 읽어 엑셀 근로소득 칸과 맞춘다.

위하고는 조회만 한다(지급일 고르기·조회 버튼만, Esc 금지). 쓰기는 엑셀에만, --apply 일 때만.
사용:  python -I wehago_paystmt_sheet_axtax.py 2026-11                 비교만 (결과 html)
       python -I wehago_paystmt_sheet_axtax.py 2026-11 --sheets 1 34   시트 번호(1부터)만
       python -I wehago_paystmt_sheet_axtax.py 2026-11 --apply         비교 후 다른 칸·빈 칸만 엑셀에 적음(백업 먼저, 노란색 표시)
읽는 값(화면지도 섹션 17): 지급일자 창 = func/pay_right 응답(num=인원), 조회 = swsa0101/pay 응답
  data_3 = 오른쪽 '전체사원' 급여항목 합계(fg_tax 1 과세 / 그 밖 비과세), data_4 = 공제 합계(소득세·지방소득세).
엑셀 열 뜻은 머리글+수식으로 정한다: 수식칸은 절대 쓰지 않는다. 중도퇴사자·일용·퇴직·사업 칸은 손대지 않는다.
"""
import sys, os, re, json, time, argparse, shutil, datetime, html
import openpyxl
from openpyxl.styles import PatternFill
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # python -I 는 스크립트 폴더를 안 넣음
from wehago_payroll_check_axtax import CDP, LIST, close_popups, is_login

sys.stdout.reconfigure(encoding="utf-8")
XLSX = r"C:\Users\admin\Desktop\1. 김은정 거래처\4.연말정산\2026년 귀속 연말정산\2026귀속 연말정산 및 지급명세서.xlsx"
SAVE_BASE = r"C:\Users\admin\Desktop\연말정산 비교표 반영"
DRAG = ".WSC_LUXDraggableDialog:visible"
YELLOW = PatternFill("solid", fgColor="FFFF00")
# 명단 상호로 하나로 안 맞는 시트: 시트 이름 → 사업자번호 (사람이 확인해 채운다)
MANUAL = {}
# 손대지 않는 시트 (2026-12-03 사용자 지정) — 시트 이름 → 이유
SKIP = {'도화구조': '과세/비과세 나눔이 위하고와 다름 — 사용자 지정 제외', '아이러브안과의원': '과세/비과세 나눔이 위하고와 다름 — 사용자 지정 제외'}
# 사람이 정한 기준(귀속/지급) — 시트 이름 → 기준. 이전 달 증명보다 먼저 쓴다 (2026-12-03 사용자 지정)
BASIS = {'큐플러스매니지먼트': '귀속', '(주)한미식품': '귀속', '(주)한미에프앤에프': '귀속', '태이재 익월': '귀속', '대진메탈': '귀속', '세무법인 역삼': '귀속', '올리브트리커뮤니케이션': '귀속', '정희농산': '귀속', '에스랩엔지니어링': '귀속', '대광건화': '귀속', '한신소망사랑': '귀속', '에스에스피코리아(비엠리츠)': '귀속', '도화기술': '귀속', '피티솔루션': '귀속', '에스에스피파트너스': '귀속', '에이블투앤티포': '귀속', '유니베라 신대방': '귀속', '남일스포츠': '귀속', '베리포커스드': '귀속', '송평': '귀속', '비엠홀딩스': '귀속', '유비컴퍼니': '귀속', '이남수부동산': '귀속', '케이엔태경이엔씨': '귀속', '플레이모도클럽': '귀속', '경상농산': '귀속', '비케이컨셉트': '귀속', '아리씨엠': '귀속', '폴라멜로': '귀속', '현진프라퍼티': '귀속', '한국대학봉사회': '귀속'}  # 2026-12-03 10월 엑셀로 증명(41번은 사용자 지정)
DAILY_MODE = {'우드브릿지': '월별', '(주)한미식품': '월별', '케이엔태경이엔씨': '월별', '플레이모도클럽': '월별', '비케이컨셉트': '월별', '폴라멜로': '월별', '피티솔루션': '일괄', '에이블투앤티포': '일괄', '로드28 문정점': '월별', '로드28위례중앙광장점': '월별', '로드28송파위례점': '월별', '트레이드콤코리아': '월별', '(주)한미에프앤에프': '월별', '태이재 익월': '월별', '한국대학봉사회': '월별', '대진메탈': '월별', '아침점심저녁 부천점': '월별', '세무법인 역삼': '월별', '도화건축사': '월별', '올리브트리커뮤니케이션': '월별', '정희농산': '월별', '에스랩엔지니어링': '월별', '광우': '월별', '대광건화': '월별', '아이러브아트센터 ': '월별', '한신소망사랑': '월별', '에스에스피코리아(비엠리츠)': '일괄', '도화기술': '일괄', '에스에스피파트너스': '월별', '유니베라 신대방': '월별', '남일스포츠': '월별', '베리포커스드': '월별', '송평': '월별', '비엠홀딩스': '월별', '유비컴퍼니': '월별', '이남수부동산': '월별', '경상농산': '월별', '아리씨엠': '월별', '큐플러스매니지먼트': '월별', '현진프라퍼티': '월별'}  # 일용 입력방법 (인사환경설정) — 2026-12-03 확인. 새 회사는 실행 끝에 'DAILY_MODE 추가' 줄이 찍히면 여기에 붙인다
SHIFT = {'(주)한미식품': {'퇴직': 1}, '대진메탈': {'기타': 1}, '태이재 익월': {'사업': 1}}  # 엑셀 m월 줄 = 위하고 지급 m+1월 (익월 지급 회사). 1번 퇴직 1~11월 전부 일치로 증명 2026-12-03. 일용 월별 경로는 이미 귀속월이라 해당 없음


def norm(s):
    return re.sub(r"\(.*?\)|\[.*?\]|㈜|\(주\)|\(유\)|\(재\)|주식회사|유한회사|\s", "", str(s or ""))


def card_norm(s):
    return re.sub(r"^\s*(\[[^\]]*\]\s*)+|㈜|\(주\)|\(유\)|\(재\)|주식회사|유한회사|\s", "", str(s or ""))


def biz_of(ws, roster):
    if ws.title in MANUAL:
        return MANUAL[ws.title], ""
    nm = norm(ws.cell(3, 3).value)
    exact = [b for n, b in roster if n == nm]
    hits = sorted(set(exact))  # 정확히 같은 상호만 — 비슷한 이름으로 다른 회사에 적지 않도록
    if not hits:  # 명단 상호가 시트 상호를 포함하는 것이 딱 하나면 그 사업자번호 (위하고 카드의 사업자번호로 다시 확인)
        hits = sorted({b for n, b in roster if n and len(b) == 10 and (nm in n or n in nm)})
    if len(hits) != 1:
        return norm(ws.cell(3, 3).value), ""   # 명단에 정확히 하나가 없으면 상호로 위하고 검색 (카드 회사명으로 다시 확인)
    return hits[0], ""


def month_row(ws, m):
    rows = [r for r in range(6, 22) if ws.cell(r, 2).value == m]
    return rows[0] if len(rows) == 1 else None


def col_meaning(ws, r):
    """C~H(+미제출 시트는 I) 열의 뜻: 인원/과세/비과세/비과세미제출/총지급/소득세/주민세. 수식칸은 'f' 표시."""
    out = {}
    hdr = {c: str(ws.cell(5, c).value or "").strip() for c in range(3, 10)}
    money = []
    for c, h in hdr.items():
        if h == "인원": out[c] = "인원"
        elif h == "소득세": out[c] = "소득세"
        elif h == "주민세": out[c] = "주민세"
        elif h.startswith("비과세"): out[c] = "비과세미제출" if "미제출" in h else "비과세"
        elif h in ("금액", "합계", "급여"): money.append(c)
    formula = {c: str(ws.cell(r, c).value or "") for c in money}
    for c in money:
        f = formula[c]
        if f.startswith("="):
            out[c] = "과세" if "-" in f else "총지급"          # SUM(D-E)=과세, SUM(D:E)=총지급
    rest = [c for c in money if c not in out]
    if len(rest) == 1 and len(money) == 2:
        out[rest[0]] = "총지급" if "과세" in out.values() else "과세"
    elif rest:
        for c in rest:
            out[c] = "총지급" if hdr[c] == "합계" else "과세"
    return out, {c for c in out if str(ws.cell(r, c).value or "").startswith("=")}


def open_screen(c, main, biz, want, menu="SWSA0101"):
    """검색 → 맞는 회사 카드 하나의 '급여' → SmartA 급여자료입력. (sa, None) 또는 (None, 이유)."""
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    # 검색 결과 카드 고르기 — 폐업[XXX]·'사용안함' 제외,
    #   사업자번호로 찾았으면 카드 사업자번호가 같은 것, 상호로 찾았으면 카드 회사명(뒤 괄호 포함)이 시트 상호(+'점')와 같은 것.
    #   여러 개면 '원천신고' 표시가 있는 것만. 끝까지 정확히 하나가 아니면 적지 않는다.
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = []
    for i in range(cards.count()):
        t = re.sub(r"\s+", " ", cards.nth(i).inner_text())
        mm = re.match(r"(.*?)\s*(\d{3})-(\d{2})-(\d{5})", t)
        if not mm or t.lstrip().startswith("[XXX]") or "사용안함" in t:
            continue
        if (biz.isdigit() and "".join(mm.groups()[1:]) == biz) or (not biz.isdigit() and card_norm(mm.group(1)) in (want, want + "점")):
            ok.append((cards.nth(i), card_norm(mm.group(1)), t))
    if len(ok) > 1:
        ok = [x for x in ok if "원천신고" in x[2]]
    if len(ok) != 1:
        return None, f"검색 결과에서 맞는 회사 {len(ok)}개 (카드 {cards.count()}개) — 안 적음"
    card_name = ok[0][1]
    ok = [ok[0][0]]
    with c.expect_page(timeout=20000) as np:
        ok[0].locator("button.btn_quick", has_text="급여").click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        sa.close(); raise SystemExit("SmartA 로그인 화면 — 중단")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(1000)
    sa.locator("a#menu_1").click(); sa.wait_for_timeout(1500)
    sa.locator(f"a#{menu}.text_link").click(); sa.wait_for_timeout(5000)
    bad = close_popups(sa)
    if bad:
        sa.close(); return None, f"모르는 창: {bad}"
    # 화면 맨 위(높이 70px 안) 글자 중 시트 상호와 같은 것이 있어야 진행 — 다른 회사 값 방지
    tops = sa.evaluate("""() => [...document.querySelectorAll('body *')].filter(e => {
        const b = e.getBoundingClientRect(); return b.top >= 0 && b.bottom < 70 && b.width > 0 && e.children.length === 0;
      }).map(e => e.innerText || '')""")
    if not any(card_norm(t) == card_name for t in tops):
        sa.close(); return None, "위하고 화면 회사명이 시트 상호와 다름 — 안 적음"
    sa.card_name = card_name
    return sa, None


def paydays(sa, y, rm):
    """귀속 rm월로 바꾸고 지급일자 창을 연다 → (창, 지급일 목록) 또는 (None, 이유). 구분 빈칸(fg_pay=0)일 때만 믿는다."""
    sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
    mb = sa.locator("td.date_day button:visible", has_text=re.compile(rf"^{rm}월$"))
    if mb.count() != 1:  # 화면이 늦게 뜬 경우 한 번 더
        sa.wait_for_timeout(3000); bad = close_popups(sa)
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1500)
    if mb.count() != 1:
        return None, f"달력 {rm}월 버튼 {mb.count()}개"
    mb.click(); sa.wait_for_timeout(2500)
    bad = close_popups(sa)
    if bad:
        return None, f"모르는 창: {bad}"
    if sa.locator("span.fakeinput:visible").first.inner_text().strip() != f"{y}.{rm:02d}":
        return None, "귀속연월이 바뀌지 않음"
    with sa.expect_response(lambda r: "func/pay_right" in r.url and f"ym_rvrs={y}{rm:02d}" in r.url, timeout=15000) as rr:
        sa.locator("div.fakebutton:visible", has_text="코드도움열기").click()
    sa.wait_for_timeout(1500)
    if "fg_pay=0&" not in rr.value.url:
        return None, "지급일자 목록이 구분으로 걸러짐(fg_pay≠0)"
    d = sa.locator(DRAG).filter(has_text="지급일자").filter(has_text="추가입력")
    if d.count() != 1:
        return None, "지급일자 창이 안 열림"
    return d, rr.value.json() or []


def read_wehago(c, main, biz, want, y, m, shotdir, tag, basis="지급"):
    """엑셀 월 줄 = 지급월(시트 41 로 확인). 귀속 전월·당월 중 지급일자가 m월인 지급일을 모두 더한다.
    지급일 하나를 고르면 구분이 바뀌어 목록이 걸러지므로, 지급일마다 SmartA 탭을 새로 연다."""
    # shortcut: 1월은 전년도 12월 귀속을 못 봄 — 1월 칸 채울 때 고칠 것
    tot = dict(인원=0, 과세=0, 비과세=0, 소득세=0, 주민세=0, 지급일수=0)
    want_pay = f"{y}{m:02d}"
    for rm in ([m] if basis == "귀속" else [x for x in (m - 1, m) if x >= 1]):
        todo, i_done = None, 0
        while True:
            sa, why = open_screen(c, main, biz, want)
            if not sa:
                return None, why
            try:
                d, days = paydays(sa, y, rm)
                if d is None:
                    return None, days
                if todo is None:
                    sa.screenshot(path=os.path.join(shotdir, f"{tag}_지급일자_귀속{rm:02d}.png"))
                    todo = [i for i, x in enumerate(days) if (str(x["dt_pay"]).replace("-", "")[:6] == want_pay or basis == "귀속") and int(x.get("num") or 0) > 0]  # 인원 0 빈 줄 제외
                    sig = [str(x["dt_pay"]) for x in days]
                elif [str(x["dt_pay"]) for x in days] != sig:
                    return None, f"귀속 {rm}월 지급일 목록이 다시 열 때 달라짐"
                if i_done >= len(todo):
                    d.locator("button.WSC_LUXButton").first.click(); sa.wait_for_timeout(800)  # X (Esc 금지)
                    break
                i = todo[i_done]; day = days[i]
                # 캔버스 표: 머리줄·줄 높이 35px(캡처 기준) — 고른 줄은 pay 응답의 지급일로 다시 확인
                dpr = sa.evaluate("devicePixelRatio")
                box = d.locator("canvas").first.bounding_box()
                sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (i + 0.5)) / dpr); sa.wait_for_timeout(500)
                d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
                with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
                    sa.get_by_role("button", name="조회", exact=True).click()
                sa.wait_for_timeout(1500)
                j = rr.value.json()
                got = {str(x.get("dt_pay")).replace("-", "") for x in j.get("data_1", [])}
                if got != {str(day["dt_pay"]).replace("-", "")}:
                    return None, f"귀속 {rm}월 지급일 {i+1}번째 고르기 실패(화면 지급일 확인 안 됨)"
                for x in j.get("data_3", []):
                    k = "과세" if str(x["fg_tax"]).strip() == "1" else "비과세"
                    tot[k] += round(float(x["am_tax"] or 0))
                ded = {str(x["nm_deduct"]).strip(): round(float(x["am_deductpay"] or 0)) for x in j.get("data_4", [])}
                tot["소득세"] += ded.get("소득세", 0); tot["주민세"] += ded.get("지방소득세", 0)
                tot["인원"] = max(tot["인원"], int(day["num"]))  # shortcut: 지급일 여러 개면 가장 큰 인원, 결과에 표시해 사람이 본다
                tot["지급일수"] += 1; i_done += 1; tot["위하고회사"] = sa.card_name
                sa.screenshot(path=os.path.join(shotdir, f"{tag}_조회_귀속{rm:02d}_{i+1}.png"))
            finally:
                sa.close()
            time.sleep(2)
    if not tot["지급일수"]:
        return None, (f"귀속 {m}월 급여 없음" if basis == "귀속" else f"지급일자가 {m}월인 급여 없음 (귀속 {m-1}·{m}월 확인)")
    tot["총지급"] = tot["과세"] + tot["비과세"]
    return tot, ""


def compare(ws, wsf, r, w):
    """엑셀 r행 ↔ 위하고 값 w. [(열, 뜻, 엑셀값, 위하고값, same|fill|diff|formula|fdiff|skip)]"""
    meaning, fcols = col_meaning(wsf, r)
    out = []
    for col, key in sorted(meaning.items()):
        old = ws.cell(r, col).value
        if key == "비과세미제출" or (key == "비과세" and "비과세미제출" in meaning.values()):
            out.append((col, key, old, None, "skip")); continue
        new = w[key]
        same = isinstance(old, (int, float)) and round(old) == new or (old in (None, "") and new == 0)  # 빈칸에 0 은 안 적음
        if col in fcols:
            kind = "formula" if same or old in (None, "", 0) else "fdiff"
        else:
            kind = "same" if same else ("fill" if old in (None, "", 0) else "diff")
        out.append((col, key, old, new, kind))
    return out


# ───────── 일용·퇴직·사업·기타(이자·배당 합산) — 2026-12-03 화면 확인 (화면지도 섹션 17) ─────────
# 모두 '지급월' 기준(검증: 사업 시트34 1~12월, 기타 시트35·퇴직 시트37·일용 시트24 10월). 엑셀 열: 일용·사업 = C 인원 / D~F 금액(병합) / G 소득세 / H 주민세,
# 퇴직·기타 = J 인원 / K 금액 / L 소득세 / M 주민세.
# 반영 시간 줄이기 (2026-12-03): 비교 때 읽은 위하고 값을 결과 폴더 위하고값.json 에 남기고,
# --apply 때 오늘 같은 월로 남긴 값이 있으면 위하고를 다시 읽지 않고 쓴다 (없는 것만 새로 읽음, --fresh = 전부 새로).
CACHE_IN, CACHE_OUT = {}, {}
CACHE_NAME = "위하고값.json"


def load_cache(y, m):
    import glob
    today = datetime.date.today()
    for d in sorted(glob.glob(os.path.join(SAVE_BASE, f"{y}-{m:02d}_*")), key=os.path.getmtime, reverse=True):
        f = os.path.join(d, CACHE_NAME)
        if os.path.exists(f) and datetime.date.fromtimestamp(os.path.getmtime(f)) == today:
            return f, json.load(open(f, encoding="utf-8"))
    return None, {}


def save_cache(outdir):
    if CACHE_OUT:
        json.dump(CACHE_OUT, open(os.path.join(outdir, CACHE_NAME), "w", encoding="utf-8"), ensure_ascii=False, default=str)


SECTIONS = {"일용": (0, "left"), "퇴직": (0, "right"), "사업": (1, "left"), "기타": (1, "right")}
ETC_KINDS = ("기타소득", "비거주사업기타소득", "이자소득", "배당소득")  # 사용자 지정: 기타는 이자(·배당)와 합산


def alive_dialogs(sa):
    return [e for e in sa.locator("div._isDialog").all()
            if e.evaluate("e=>getComputedStyle(e).display!='none' && e.getBoundingClientRect().width>0")]


def close_alerts(sa):
    """'자료 없음'·'조회조건 누락' 안내창만 확인으로 닫는다. 그 밖의 창 문구는 돌려준다(누르지 않음)."""
    for _ in range(4):
        ds = alive_dialogs(sa)
        if not ds:
            return None
        t = ds[-1].inner_text()
        if "존재하지 않습니다" in t or "누락된 부분" in t:
            ds[-1].get_by_role("button", name="확인").click(); sa.wait_for_timeout(800)
        elif "장기요양보험료 산정 방식" in t:
            ds[-1].get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(800)
        else:
            return t.strip().splitlines()[0][:60]
    return "창이 계속 뜸"


def goto_menu(sa, name, query, keep_old=False):
    """메뉴 검색으로 화면 이동 → (새 탭, 이유). 메뉴 항목은 화면을 새 탭으로 연다 (2026-12-03 확인).
    새 탭이 같은 회사(companyID)인지 확인하고 원래 탭은 닫는다. 실패면 (원래 탭, 이유)."""
    sa.bring_to_front(); sa.wait_for_timeout(500)
    box = sa.get_by_placeholder("메뉴명을 입력해주세요.(F10)")
    box.fill(""); box.click(); box.press_sequentially(query, delay=120); sa.wait_for_timeout(2500)
    it = sa.locator("p:visible", has_text=name)  # 검색 결과 항목 (제목 H1 과 구분)
    if it.count() != 1:
        return sa, f"메뉴 검색에 '{name}' 항목 {it.count()}개"
    # 글자(P)·좌표 클릭은 안 열림 — 바깥 A 요소를 눌러야 열린다
    with sa.context.expect_page(timeout=30000) as pg:
        it.first.locator("xpath=ancestor::a[1]").click()
    new = pg.value
    cid = lambda u: (re.search(r"companyID=([^&]+)", u) or [None, None])[1]
    for _ in range(40):
        new.wait_for_timeout(1000)
        if name in new.locator("h1:visible, h2:visible").all_inner_texts():
            break
    else:
        new.close(); return sa, f"'{name}' 화면이 안 열림"
    if not cid(sa.url) or cid(new.url) != cid(sa.url):
        new.close(); return sa, "새 탭 회사가 원래 탭과 다름 — 안 읽음"
    new.card_name = getattr(sa, "card_name", "")
    if not keep_old:
        sa.close()
    new.bring_to_front(); new.wait_for_timeout(2500)
    return new, None


def click_mgmt_and_query(sa, url_part):
    tab = sa.get_by_text("관리용", exact=True).locator("visible=true")
    if tab.count():
        tab.first.click(); sa.wait_for_timeout(2500)
    close_alerts(sa)
    with sa.expect_response(lambda r: url_part in r.url, timeout=25000) as rr:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click()
    sa.wait_for_timeout(1500)
    bad = close_alerts(sa)
    return rr.value, bad


def by_month(rows, date_key, pid_key, amt, inc, inh):
    out = {}
    for x in rows:
        d = str(x.get(date_key) or "").replace("-", "")
        if len(d) < 6:
            continue
        a = out.setdefault(d[:6], [set(), 0, 0, 0])
        a[0].add(x.get(pid_key)); a[1] += round(x.get(amt) or 0); a[2] += round(x.get(inc) or 0); a[3] += round(x.get(inh) or 0)
    return {k: dict(인원=len(v[0]), 금액=v[1], 소득세=v[2], 주민세=v[3]) for k, v in out.items()}


def read_others(c, main, biz, want, y, shotdir, tag):
    """한 회사의 사업·기타·퇴직·일용 월별 합계. {구역: {YYYYMM: 값} 또는 '이유'}. 일용은 일괄 화면의 m월만(아래 read_daily)."""
    sa, why = open_screen(c, main, biz, want)
    if not sa:
        return None, why
    res = {}
    try:
        # 사업 — swbu0108/mngm/total : order_num '0' 줄이 사람별 지급, dd_pay = 지급일
        sa, why = goto_menu(sa, "사업소득자료제출집계표", "사업소득자료제출")
        if why:
            res["사업"] = why
        else:
            r, bad = click_mgmt_and_query(sa, "swbu0108/mngm/total")
            if f"dt_from={y}01" not in r.url or f"dt_to={y}12" not in r.url:
                res["사업"] = "조회 기간이 1~12월이 아님"
            else:
                rows = [x for x in (r.json().get("grp1") or []) if str(x.get("order_num")) == "0"]
                res["사업"] = by_month(rows, "dd_pay", "no_social", "am_pay", "am_income", "am_inhabit")
        time.sleep(2)
        # 기타·이자·배당 — swet0106/detail : 구분(ty_income)마다 조회, sub_sum_flag '0' 줄, ymd_pay = 지급일, 금액 = 지급총액(am_pay)
        sa, why = goto_menu(sa, "기타이자배당소득자료제출집계표", "기타이자배당소득")
        if why:
            res["기타"] = why
        else:
            tab = sa.get_by_text("관리용", exact=True).locator("visible=true")
            if tab.count():
                tab.first.click(); sa.wait_for_timeout(2500)
            close_alerts(sa)
            allrows, err = [], None
            for label in ETC_KINDS:
                cur = sa.locator("span.fakeinput:visible").filter(has_text=re.compile(r"^\d\. ")).first
                opt = sa.locator("li:visible").filter(has_text=re.compile(rf"^\s*\d\.\s*{label}\s*$"))
                try:
                    if re.sub(r"^\d\.\s*", "", cur.inner_text().strip()) == label:
                        with sa.expect_response(lambda r: "swet0106/detail" in r.url, timeout=20000) as rr:
                            sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click()
                    else:
                        if not opt.count():
                            b = cur.locator("xpath=..").bounding_box()
                            sa.mouse.click(b["x"] + b["width"] - 10, b["y"] + b["height"] / 2); sa.wait_for_timeout(1200)
                        with sa.expect_response(lambda r: "swet0106/detail" in r.url, timeout=20000) as rr:
                            opt.first.click()   # 고르면 바로 조회됨
                    sa.wait_for_timeout(1500)
                    bad = close_alerts(sa)
                    if bad:
                        err = f"{label}: 모르는 창 {bad}"; break
                    if f"from={y}01" not in rr.value.url or f"to={y}12" not in rr.value.url:
                        err = f"{label}: 조회 기간이 1~12월이 아님"; break
                    allrows += [x for x in (rr.value.json().get("grp_1") or []) if str(x.get("sub_sum_flag")) == "0"]
                except Exception as e:
                    err = f"{label}: " + str(e).splitlines()[0][:60]; break
                time.sleep(2)
            res["기타"] = err or by_month(allrows, "ymd_pay", "no_social", "am_pay", "am_income", "am_inhabit")
        time.sleep(2)
        # 퇴직 — swre0106/main/manage : ym_pay = 지급년월, 세액 = 차감원천징수세액(tax_chaincome/tax_chainhabit, 시트37로 확인)
        sa, why = goto_menu(sa, "퇴직소득자료제출집계표", "퇴직소득자료제출")
        if why:
            res["퇴직"] = why
        else:
            r, bad = click_mgmt_and_query(sa, "swre0106/main/manage")
            if f"dt_payfrom={y}01" not in r.url:
                res["퇴직"] = "조회 기간이 1월부터가 아님"
            else:
                res["퇴직"] = by_month(r.json().get("grp_1") or [], "ym_pay", "cd_emp", "am_income", "tax_chaincome", "tax_chainhabit")
        return sa, res
    except SystemExit:
        sa.close(); raise
    except Exception as e:
        sa.close()
        return None, "오류: " + str(e).splitlines()[0][:80]


def _safe(fn, sa, y, mm):
    """오류가 나도 탭을 돌려받아 닫을 수 있게 (안 그러면 새 탭이 남는다)."""
    try:
        return fn(sa, y, mm)
    except Exception as e:
        return "오류: " + str(e).splitlines()[0][:60]


def read_daily(sa, y, mm, mode=None):
    """일용 mm월 → (탭, 값|이유). 회사 설정(인사환경설정 '일용직 급여 입력방법')에 따라 화면이 다르다:
    - 2.일괄 → 일용직급여일괄입력 → '지급명세서(제출집계표)' 탭 → 지급기간 mm월 → '총합계' 줄 (시트 24 증명)
    - 1.월별 → 일괄 화면에 '월별로 되어 있습니다' 창 (확인 누르면 환경설정으로 감 — 누르지 않고 그 탭을 닫음)
              → 일용직근로소득조회 → 조회 → swsa0120/total_01 의 grp1, 귀속월(ym_rvrs) 기준 (시트 1·40 증명, 2026-12-03)
    mode('일괄'|'월별', DAILY_MODE)를 알면 해당 화면으로 바로 간다. 돌려준 탭에 daily_mode 를 적는다. 이 함수 뒤엔 탭을 닫는다."""
    if mode == "월별":
        sa, why = goto_menu(sa, "일용직근로소득조회", "일용직근로소득조회")
        if why:
            return sa, why
        sa.daily_mode = "월별"
        return sa, _safe(_daily_monthly, sa, y, mm)
    new, why = goto_menu(sa, "일용직급여일괄입력", "일용직급여일괄", keep_old=True)
    if why:
        return sa, why
    bad = close_alerts(new)
    if bad and "월별로 되어" in bad:
        new.close()
        return read_daily(sa, y, mm, "월별")
    sa.close()
    if bad:
        return new, f"모르는 창(누르지 않음): {bad}"
    new.daily_mode = "일괄"
    return new, _safe(_daily_body, new, y, mm)


def _daily_monthly(sa, y, mm):
    sa.wait_for_timeout(1500)
    bad = close_alerts(sa)
    if bad:
        return f"모르는 창(누르지 않음): {bad}"
    with sa.expect_response(lambda r: "swsa0120/total_01" in r.url, timeout=25000) as rr:
        sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click(timeout=10000)
    sa.wait_for_timeout(1500)
    if f"ym_insa={y}" not in rr.value.url:
        return "조회 연도가 다름"
    j = rr.value.json()
    if not j or not (j.get("grp1") if isinstance(j, dict) else None):  # 자료 없는 회사는 빈 {} 이 온다 (시트 34·35·37)
        return dict(인원=0, 금액=0, 소득세=0, 주민세=0)
    # 분기 소계 줄은 ym_pay 가 '2/4분기' 같은 글자 — 6자리 지급월 줄만
    rows = [x for x in j["grp1"] if re.fullmatch(r"\d{6}", str(x.get("ym_pay"))) and str(x.get("ym_rvrs")) == f"{y}{mm:02d}"]
    if len(rows) > 1:
        return f"귀속 {mm}월 줄 {len(rows)}개"
    if not rows:
        return dict(인원=0, 금액=0, 소득세=0, 주민세=0)
    x = rows[0]
    return dict(인원=round(float(x["emp_count"])), 금액=round(float(x["total_pay"])),
                소득세=round(float(x["sum_incomtax"])), 주민세=round(float(x["sum_resitax"])))


def _daily_body(sa, y, mm):
    sa.get_by_text("지급명세서(제출집계표)", exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(3000)
    close_alerts(sa)
    sa.locator("div.fakebutton:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1200)
    mb = sa.locator("td.date_day button:visible", has_text=re.compile(rf"^{mm}월$"))
    if mb.count() != 1:
        return f"달력 {mm}월 버튼 {mb.count()}개"
    mb.click(); sa.wait_for_timeout(4000)
    bad = close_alerts(sa)
    if bad:
        return f"모르는 창(누르지 않음): {bad}"
    shown = [t for t in sa.locator("span.fakeinput:visible").all_inner_texts() if re.fullmatch(r"\d{4}\.\d{2}", t.strip())]
    if f"{y}.{mm:02d}" not in shown:
        return "지급기간이 바뀌지 않음"
    tr = sa.locator("tr:visible", has_text="총합계")
    if tr.count() != 1:
        return f"총합계 줄 {tr.count()}개"
    nums = [int(x.strip().replace(",", "")) for x in tr.first.locator("td").all_inner_texts() if re.fullmatch(r"[\d,]+", x.strip())]
    if not nums:
        return dict(인원=0, 금액=0, 소득세=0, 주민세=0)
    if len(nums) != 6:
        return f"총합계 숫자 {len(nums)}개(6개여야 함)"
    return dict(인원=nums[0], 금액=nums[2], 소득세=nums[4], 주민세=nums[5])  # 근로자수·건수·총지급·비과세·소득세·지방소득세


def section_cells(ws, wsf, sec, mm):
    """구역의 mm월 줄 칸: {뜻: 열} 과 줄 번호. 금액은 D~F(병합) 중 값이 있는 칸, 없으면 D."""
    idx, side = SECTIONS[sec]
    hdrs = [r for r in range(21, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip() == "월"]
    if len(hdrs) < 2:
        return None, None
    h = hdrs[idx]
    rows = [r for r in range(h + 1, h + 18) if ws.cell(r, 2).value == mm]
    if len(rows) != 1:
        return None, None
    r = rows[0]
    if side == "right":
        return r, {"인원": [10], "금액": [11], "소득세": [12], "주민세": [13]}
    # 금액 칸이 비어 있으면 같은 구역 다른 달이 가장 많이 쓰는 열(D/E/F)에 적는다 — 10·26번 사업은 F (2026-12-03)
    use = {c: sum(1 for rr in range(h + 1, h + 18) if isinstance(ws.cell(rr, c).value, (int, float)) and ws.cell(rr, c).value) for c in (4, 5, 6)}
    money = sorted((4, 5, 6), key=lambda c: -use[c])
    return r, {"인원": [3], "금액": money, "소득세": [7], "주민세": [8]}


def compare_section(ws, wsf, r, cols, w):
    """[(열, 뜻, 엑셀값, 위하고값, same|fill|diff|formula|multi)]"""
    out = []
    for key, cands in cols.items():
        vals = [(c, ws.cell(r, c).value) for c in cands]
        isf = [c for c in cands if str(wsf.cell(r, c).value or "").startswith("=")]
        filled = [(c, v) for c, v in vals if isinstance(v, (int, float)) and v and c not in isf]
        new = w[key]
        if len(filled) > 1:
            out.append((cands[0], key, [v for _, v in filled], new, "multi")); continue
        col, old = filled[0] if filled else (next((c for c in cands if c not in isf), cands[0]), ws.cell(r, cands[0]).value)
        if col in isf:
            out.append((col, key, old, new, "formula")); continue
        same = (isinstance(old, (int, float)) and round(old) == new) or (old in (None, "", 0) and new == 0)
        out.append((col, key, old, new, "same" if same else ("fill" if old in (None, "", 0) else "diff")))
    return out


def read_one_others(c, main_pg, biz, want, y, m, outdir, k, ws, learned):
    """한 회사 사업·기타·퇴직 + 일용(m-1, m) → (res, 카드이름) 또는 (이유, '')."""
    sa, res = read_others(c, main_pg, biz, want, y, outdir, f"{k:02d}")
    if not sa:
        return res, ""
    try:
        res["일용"] = {}
        for mm in (m - 1, m):  # 일용은 월마다 따로 조회 (전월 = 증명용)
            d = None
            if mm >= 1:
                sa, d = read_daily(sa, y, mm, DAILY_MODE.get(ws.title))
                if getattr(sa, "daily_mode", None) and ws.title not in DAILY_MODE:
                    learned[ws.title] = sa.daily_mode
            if isinstance(d, str):
                res["일용"] = d; break
            if d is not None:
                res["일용"][f"{y}{mm:02d}"] = d
            time.sleep(2)
    except Exception as e:
        res["일용"] = "오류: " + str(e).splitlines()[0][:60]
    finally:
        sa.close()
    return res, getattr(sa, "card_name", "")


def run_others(c, main_pg, wbv, wbf, roster, y, m, a, outdir, rows, path):
    changes = 0
    zero = dict(인원=0, 금액=0, 소득세=0, 주민세=0)
    learned = {}  # 이번에 새로 알게 된 일용 입력방법 → 끝에 DAILY_MODE 추가 줄로 찍음
    learned_shift = {}  # 새로 증명된 익월 지급 구역 → 끝에 SHIFT 추가 후보로 남김
    for k, wsf in enumerate(wbf.worksheets, 1):
        ws = wbv[wsf.title]
        if (a.sheets and k not in a.sheets) or not norm(ws.cell(3, 3).value) or ws.title == "양식":
            continue
        if ws.title in SKIP:
            rows.append((k, ws.title, "제외", "[기타소득들] " + SKIP[ws.title])); continue
        biz, why = biz_of(ws, roster)
        if not biz:
            rows.append((k, ws.title, "확인필요", "[기타소득들] " + why)); continue
        want = norm(ws.cell(3, 3).value)
        ck = f"기타소득들|{ws.title}|{y}-{m:02d}"
        cached = ck in CACHE_IN
        if cached:
            res = dict(CACHE_IN[ck]); card = res.pop("_card", "")
            CACHE_OUT[ck] = CACHE_IN[ck]
        else:
            res, card = read_one_others(c, main_pg, biz, want, y, m, outdir, k, ws, learned)
            if isinstance(res, str):
                rows.append((k, ws.title, "확인필요", f"[기타소득들] {res}")); print(f"[시트 {k}] 기타소득들 확인필요 — {res}", flush=True); continue
            CACHE_OUT[ck] = dict(res, _card=card); save_cache(outdir)
        notes, diff, filled, bad_secs = [f"위하고: {card}"], 0, 0, 0
        for sec in ("일용", "퇴직", "사업", "기타"):
            data = res.get(sec)
            if isinstance(data, str):
                notes.append(f"{sec}: 못 읽음 — {data}"); bad_secs += 1; continue
            # ① 전월 엑셀로 증명 (엑셀 전월이 비어 있으면 위하고 전월도 0이어야 함). sh = SHIFT(위하고 지급월 = 엑셀월 + sh)
            sh = SHIFT.get(ws.title, {}).get(sec, 0)
            wm = lambda mm: data.get(f"{y}{mm + sh:02d}", zero)
            rp, cp = section_cells(ws, wsf, sec, m - 1)
            if rp:
                bad_of = lambda chk: [x[1] for x in chk if x[1] != "인원" and x[4] in ("diff", "multi", "fill")]  # 인원은 증명에서 뺀다(근로와 같게, 2번 사업 7·10월 인원만 다름 2026-12-03)
                badp = bad_of(compare_section(ws, wsf, rp, cp, wm(m - 1)))
                if badp and sec != "일용" and ws.title not in SHIFT:  # 익월 지급 회사인지 한 번 더 (0 아닌 값이 하나는 같아야 인정)
                    chk1 = compare_section(ws, wsf, rp, cp, data.get(f"{y}{m:02d}", zero))
                    if not bad_of(chk1) and any(x[4] == "same" and x[3] for x in chk1):
                        sh, badp = 1, []
                        wm = lambda mm: data.get(f"{y}{mm + 1:02d}", zero)
                        learned_shift.setdefault(ws.title, {})[sec] = 1
                        notes.append(f"{sec}: 엑셀 월 = 위하고 지급월 - 1 로 증명됨 (SHIFT 추가 후보)")
                if badp:
                    notes.append(f"{sec}: {m-1}월 엑셀과 위하고가 다름({','.join(badp)}) — 안 적음"); bad_secs += 1; continue
            # ② 이번 달
            r, cols = section_cells(ws, wsf, sec, m)
            if not r:
                notes.append(f"{sec}: {m}월 줄 못 찾음"); bad_secs += 1; continue
            if sh and m + sh > 12:
                notes.append(f"{sec}: {m}월 줄은 위하고 다음 해 지급분 — 안 봄"); continue
            for col, key, old, new, kind in compare_section(ws, wsf, r, cols, wm(m)):
                cell = f"{openpyxl.utils.get_column_letter(col)}{r}"
                if kind == "multi":
                    notes.append(f"{sec} {cell}({key}): 금액 칸 여러 개에 값 — 안 고침"); bad_secs += 1
                elif kind == "formula":
                    notes.append(f"{sec} {cell}({key}) 수식칸 — 안 고침, 위하고 값 {new}")
                elif kind in ("fill", "diff"):
                    filled += kind == "fill"; diff += kind == "diff"
                    notes.append(f"{sec} {cell}({key}): {old if old not in (None, '') else '빈칸'} → {new}")
                    if a.apply:
                        wsf.cell(r, col).value = new; wsf.cell(r, col).fill = YELLOW; changes += 1
        st = "다름" if diff else ("새로채움" if filled else ("확인필요" if bad_secs else "같음"))
        rows.append((k, ws.title, st, "[기타소득들] " + " / ".join(notes)))
        print(f"[시트 {k}] 기타소득들 {st} (다른 칸 {diff}, 빈 칸 {filled}, 못 한 구역 {bad_secs})", flush=True)
        write_html(path, f"{y}-{m:02d}", rows, False)
        if not cached:
            time.sleep(3)
    if learned_shift:
        f = os.path.join(outdir, "SHIFT_추가.txt")
        open(f, "w", encoding="utf-8").write(repr(learned_shift))
        print(f"SHIFT 추가 {len(learned_shift)}곳 → {f} 내용을 스크립트 SHIFT 에 붙인다", flush=True)
    if learned:  # 화면에 상호가 찍히지 않게 시트 번호만 — 실제 이름은 파일에
        f = os.path.join(outdir, "DAILY_MODE_추가.txt")
        open(f, "w", encoding="utf-8").write(repr(learned))
        print(f"DAILY_MODE 추가 {len(learned)}곳 → {f} 내용을 스크립트 DAILY_MODE 에 붙인다", flush=True)
    return changes


def write_html(path, ym, rows, applied):
    tr = "".join(f"<tr class='{html.escape(s)}'><td>{k}</td><td>{html.escape(t)}</td><td>{html.escape(s)}</td><td>{html.escape(n)}</td></tr>"
                 for k, t, s, n in rows)
    with open(path, "w", encoding="utf-8") as f:
        f.write(f"""<!doctype html><meta charset="utf-8"><title>비교표 {ym}</title>
<style>body{{font-family:sans-serif;margin:16px}}td,th{{border:1px solid #ccc;padding:4px 8px;vertical-align:top}}table{{border-collapse:collapse}}
.다름,.새로채움{{background:#ffd}}.확인필요{{background:#fdd}}</style>
<h2>연말정산 및 지급명세서 비교표 — 귀속 {ym} 근로소득 ({'엑셀 반영함' if applied else '비교만'})</h2>
<p>만든 시각 {datetime.datetime.now():%Y-%m-%d %H:%M} · 값 = 위하고 급여자료입력 오른쪽 '전체사원' 합계</p>
<table><tr><th>시트</th><th>시트 이름</th><th>결과</th><th>내용 (칸: 엑셀 → 위하고)</th></tr>{tr}</table>""")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym")
    ap.add_argument("--sheets", type=int, nargs="*", default=[])
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--basis", choices=["auto", "지급", "귀속"], default="auto", help="auto = 이전 달 엑셀로 귀속/지급 기준 증명")
    ap.add_argument("--part", choices=["전체", "근로", "기타소득들"], default="전체", help="근로 = 근로소득만, 기타소득들 = 일용·퇴직·사업·기타(이자·배당)")
    ap.add_argument("--row-month", type=int, help="엑셀에서 맞춰 볼 월 줄 (기본=귀속월, 익월 지급 확인용)")
    ap.add_argument("--fresh", action="store_true", help="반영 때도 저장된 위하고 값 안 쓰고 전부 새로 읽음")
    a = ap.parse_args()
    y, m = map(int, a.ym.split("-"))
    if a.apply and os.path.exists(os.path.join(os.path.dirname(XLSX), "~$" + os.path.basename(XLSX))):
        raise SystemExit("엑셀 파일이 열려 있음 — 닫고 다시 실행")
    roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or "")))
              for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
    wbv = openpyxl.load_workbook(XLSX, data_only=True)       # 계산된 값 (비교용)
    wbf = openpyxl.load_workbook(XLSX)                       # 수식 그대로 (쓰기용)
    outdir = os.path.join(SAVE_BASE, f"{y}-{m:02d}_{datetime.datetime.now():%H%M}")
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, f"비교결과_{y}-{m:02d}.html")
    rows, changes = [], 0
    if a.apply and not a.fresh:
        f, data = load_cache(y, m)
        CACHE_IN.update(data)
        print(f"저장된 위하고 값 사용: {f} ({len(data)}건) — 없는 것만 새로 읽음" if f else "오늘 저장된 위하고 값 없음 — 전부 새로 읽음", flush=True)
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main_pg = mains[0]; main_pg.bring_to_front()
        for k, wsf in enumerate(wbf.worksheets if a.part != "기타소득들" else [], 1):
            ws = wbv[wsf.title]
            if (a.sheets and k not in a.sheets) or not norm(ws.cell(3, 3).value) or ws.title == "양식":
                continue
            r = month_row(ws, a.row_month or m)
            if ws.title in SKIP:
                rows.append((k, ws.title, "제외", SKIP[ws.title])); print(f"[시트 {k}] 제외", flush=True); continue
            biz, why = biz_of(ws, roster)
            if not r or not biz:
                rows.append((k, ws.title, "확인필요", why or f"{m}월 줄을 못 찾음")); continue
            def read(mm, b):
                ck = f"근로|{ws.title}|{y}-{mm:02d}|{b}"
                if ck in CACHE_IN:
                    CACHE_OUT[ck] = CACHE_IN[ck]
                    return tuple(CACHE_IN[ck])
                try:
                    out = read_wehago(c, main_pg, biz, norm(ws.cell(3, 3).value), y, mm, outdir, f"{k:02d}_{b}{mm:02d}", b)
                except SystemExit:
                    raise
                except Exception as e:
                    out = (None, "오류: " + str(e).splitlines()[0][:80])
                if out[0]:  # 실패는 남기지 않는다 (반영 때 다시 읽음)
                    CACHE_OUT[ck] = list(out); save_cache(outdir)
                time.sleep(3)
                return out

            # ① 이전 달 엑셀 줄로 회사·기준(귀속월/지급월)을 증명 — 정확히 맞는 기준이 없으면 적지 않는다
            basis, proof = (a.basis, "기준 지정") if a.basis != "auto" else (None, "")
            if basis is None and ws.title in BASIS:
                basis, proof = BASIS[ws.title], f"{BASIS[ws.title]}월 기준(사용자 지정)"
            rp = month_row(ws, m - 1)
            if basis is None:
                if not rp or not any(isinstance(ws.cell(rp, cc).value, (int, float)) and ws.cell(rp, cc).value for cc in range(4, 10)):
                    rows.append((k, ws.title, "확인필요", f"엑셀 {m-1}월 줄이 비어 회사·기준을 증명 못 함 — 안 적음"))
                    print(f"[시트 {k}] 확인필요 — {m-1}월 증명 불가", flush=True); continue
                tried, okb = [], []
                for b in ("귀속", "지급"):
                    wp, why = read(m - 1, b)
                    cells = compare(ws, wsf, rp, wp) if wp else None
                    bad = [f"{openpyxl.utils.get_column_letter(x[0])}{rp}({x[1]}) {x[2]}→{x[3]}" for x in (cells or [])
                           if x[4] in ("diff", "fdiff") and x[1] != "인원"]  # 인원·엑셀 빈칸은 증명에서 뺌 — 금액·세액으로 증명
                    proved = [x for x in (cells or []) if x[4] == "same" and x[1] != "인원" and x[3]]
                    if cells is not None and not bad and proved:
                        okb.append(b)
                    tried.append(f"{b}: " + (why if not wp else ("일치" if b in okb else "불일치 " + ", ".join(bad))))
                if len(okb) == 1:
                    basis, proof = okb[0], f"{m-1}월 엑셀과 {okb[0]}월 기준만 일치"
                elif len(okb) == 2:  # 두 기준 다 맞음 → 이번 달도 두 기준 값이 같을 때만 믿는다
                    w1, w2 = read(m, "귀속"), read(m, "지급")
                    keys = ("인원", "과세", "비과세", "소득세", "주민세")
                    if not w1[0] and not w2[0]:
                        rows.append((k, ws.title, "확인필요", f"{m-1}월은 증명됨, 위하고에 {m}월 급여 없음 ({w1[1]})"))
                        print(f"[시트 {k}] 확인필요 — {m}월 급여 없음", flush=True); continue
                    if w1[0] and w2[0] and all(w1[0][x] == w2[0][x] for x in keys):
                        basis, proof = "귀속", f"{m-1}월 두 기준 다 일치, {m}월 두 기준 값 같음"
                    else:
                        rows.append((k, ws.title, "확인필요", f"{m-1}월은 귀속·지급 두 기준 다 맞는데 {m}월은 기준에 따라 값이 다름 — 사람이 기준 정해야 함 (귀속: {w1[0] and {x: w1[0][x] for x in keys} or w1[1]} / 지급: {w2[0] and {x: w2[0][x] for x in keys} or w2[1]})"))
                        print(f"[시트 {k}] 확인필요 — 기준 애매", flush=True); continue
                if basis is None:
                    rows.append((k, ws.title, "확인필요", f"{m-1}월 엑셀과 위하고가 어느 기준으로도 안 맞음 — 안 적음 ({'; '.join(tried)})"))
                    print(f"[시트 {k}] 확인필요 — {m-1}월 증명 실패", flush=True); continue
            # ② 증명된 기준으로 이번 달
            w, why = read(m, basis)
            if not w:
                rows.append((k, ws.title, "확인필요", f"[{proof}] {why}")); print(f"[시트 {k}] 확인필요 — {why}", flush=True); continue
            notes, diff, filled = [f"[{proof}] 위하고: {w.get('위하고회사', '')}"], 0, 0
            if w["지급일수"] > 1:
                notes.append(f"지급일 {w['지급일수']}개 — 합산, 인원은 가장 큰 값")
            for col, key, old, new, kind in compare(ws, wsf, r, w):
                cell = f"{openpyxl.utils.get_column_letter(col)}{r}"
                if kind == "skip":
                    notes.append(f"{cell}: 제출/미제출 비과세 구분 못 함 — 사람 확인")
                elif kind in ("formula", "fdiff"):
                    notes.append(f"{cell}({key}) 수식칸 — 안 고침, 위하고 값 {new}")
                elif kind in ("fill", "diff"):
                    filled += kind == "fill"; diff += kind == "diff"
                    notes.append(f"{cell}({key}): {old if old not in (None, '') else '빈칸'} → {new}")
                    if a.apply:
                        wsf.cell(r, col).value = new; wsf.cell(r, col).fill = YELLOW; changes += 1
            st = "다름" if diff else ("새로채움" if filled else "같음")
            rows.append((k, ws.title, st, " / ".join(notes)))
            print(f"[시트 {k}] {st} (다른 칸 {diff}, 빈 칸 {filled}) 기준 {basis}", flush=True)
            write_html(path, f"{y}-{m:02d}", rows, False)
        if a.part != "근로":
            changes += run_others(c, main_pg, wbv, wbf, roster, y, m, a, outdir, rows, path)
    if a.apply and changes:
        bdir = os.path.join(os.path.dirname(XLSX), "백업")  # 원본 옆에 백업이 쌓이지 않게 (사용자 요청 2026-12-03)
        os.makedirs(bdir, exist_ok=True)
        bak = os.path.join(bdir, os.path.basename(XLSX).replace(".xlsx", f"_백업_{datetime.datetime.now():%Y%m%d_%H%M}.xlsx"))
        shutil.copy2(XLSX, bak)
        wbf.save(XLSX)
        print("백업:", bak)
    save_cache(outdir)
    write_html(path, f"{y}-{m:02d}", rows, a.apply and changes > 0)
    print(f"엑셀 고친 칸 {changes}개" if a.apply else "비교만 함 (엑셀 안 바꿈)")
    print("결과:", path)


if __name__ == "__main__":
    main()
