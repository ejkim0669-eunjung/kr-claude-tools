# -*- coding: utf-8 -*-
"""명령: "세무법인역삼 외상매출금" (2026-12-08 사용자 지정, 화면지도 섹션 36)
세무포털(세무사 CMS) 월별조회 성공분 → 본점 세무법인 역삼 통장(구분 2.엑셀, 금융거래처 98006 cms 이체) 업로드 → 가능만 전송
→ 일반전표에서 이전 작업분대로 고침(차변 보통예금→기타제예금, 대변 계정 외상매출금/외상매출금(인센)·부서 = 그 거래처의 가장 최근 입금 줄).

사람: 9333 크롬에 세무포털(www.semuportal.com)·위하고 로그인.
python -I wehago_yeoksam_ar_axtax.py --month 2026-12            미리보기(읽기만): 세무포털 월별조회 엑셀 받기 → 본점 일반전표 7/1~오늘 읽기
                                                                  → 업로드 파일(장부에 이미 있는 건 뺌) → 일반전표 고칠 칸 보기
python -I wehago_yeoksam_ar_axtax.py --month 2026-12 --apply    ★쓰기: 위 + 통장 '엑셀서식 불러오기'(추가로 반영) → '가능'만 전표전송(중복은 안 보냄)
                                                                  → 일반전표 고치기 → 재조회 대조
--step download|upload|send|fix 로 한 단계만. --file 월별조회.xls 로 받기 건너뜀.
--apply 는 같은 날 미리보기가 받은 월별조회 xls·일반전표(HIST)를 다시 씀(받기·7월~ 읽기 생략), --fresh = 새로. 단계별·전체 걸린 시간은 결과 파일에.
상호·금액은 화면에 안 냄. 쓰기는 편집칸 값이 지금 값과 같을 때만(W.edit). Esc 안 씀."""
import argparse, collections, datetime, glob, json, os, re, sys, time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(HERE, "세무포털_미수금")
CMS_TRADE = "0000098006"   # 금융거래처 'cms 이체'
BANK_ACCT = ("10300", "103")   # 통장 업로드 분개 차변(보통예금) → 고칠 대상
CMS_ACCT = ("10400", "104")    # 이전 작업분 차변 기타제예금 (계정 칸에 치는 값)
AR = {"10800": "108", "11200": "112"}   # 외상매출금 / 외상매출금(인센)
say = W.say


def tab_title_ok(t):
    return t.endswith(" - 세무법인 역삼")   # 사무소 이름이 다른 회사 머리에도 보여서 본문 글자 말고 제목(본점)으로


def firm_tab(c, kind):
    """W.firm_tab 대신: 본점 세무법인 역삼 SmartA 탭을 제목으로 고름. 없으면 메인에서 '[본점]' 카드의 회계 버튼으로 연다."""
    tabs = [x for x in c.pages if f"smarta.wehago.com/#/smarta/{kind}" in x.url and tab_title_ok(x.title())]
    if len(tabs) == 1:
        return tabs[0], False
    if tabs:
        raise W.Stop(f"본점 탭 {len(tabs)}개 — 하나만 두세요")
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1 or W.is_login(main[0]):
        raise W.Stop("위하고 메인 탭 없음/로그인 화면")
    main = main[0]
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(W.biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
    from wehago_card_cash_match_axtax import pick_quick
    btns = pick_quick(main, "회계", "본점")   # 같은 번호 회사 3개(본점·미수금정리용·본지점통합) — 사용자: 본점 코드만
    if btns.count() != 1:
        raise W.Stop(f"본점 회계 버튼 {btns.count()}개")
    with c.expect_page(timeout=90000) as np:
        btns.first.click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    if W.is_login(sa) or not tab_title_ok(sa.title()):
        raise W.Stop("본점 SmartA 가 아님/로그인 화면")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    return sa, True


W.FIRM = "세무법인역삼"   # 명단 상호(norm) — 사업자번호 찾기용
W.firm_tab = firm_tab


def amt(r):
    return int(r.get("mn_bungae2") or r.get("mn_bungae") or r.get("mn_bungae1") or 0)


def history(rows):
    """거래처 → 가장 최근 날짜의 외상매출금/인센 대변 줄들(계정·부서 있는 것). 그날 (계정, 부서)가 둘 이상이면 정하지 않음."""
    by = collections.defaultdict(list)
    for r in rows:
        if str(r.get("cd_acctit")) in AR and str(r.get("ty_gubn")) == "4" and r.get("cd_dept"):
            by[r.get("cd_trade")].append(r)
    last = {}
    for t, L in by.items():
        top = max(str(r["da_date"]) for r in L)
        kinds = {(str(r["cd_acctit"]), str(r["cd_dept"])): r for r in L if str(r["da_date"]) == top}
        last[t] = list(kinds.values())[0] if len(kinds) == 1 else None   # None = 그날 둘 이상
    return last


def plan_fix(rows, ym, hist_rows=None):
    """ym 달의 통장 업로드 전표(차변 보통예금 거래처 cms 이체 + 대변 외상매출금/인센) → [(i, 칸, 지금값, 넣을값, 설명)].
    hist_rows: 계정·부서를 배울 줄(기본 rows). 이전 줄이 없는 거래처는 '확인필요'."""
    last = history([r for r in (hist_rows or rows) if not (str(r.get("da_date", "")).startswith(ym) and str(r.get("ty_gubn")) == "4"
                                                         and not r.get("cd_dept"))])   # 아직 안 고친 줄은 배우는 데서 뺌
    slips = collections.defaultdict(list)
    for i, r in enumerate(rows):
        if str(r.get("da_date", "")).startswith(ym):
            slips[(str(r["da_date"]), r["no_acct"])].append(i)
    todo, need = [], []
    for k, idx in sorted(slips.items()):
        dr = [i for i in idx if str(rows[i].get("ty_gubn")) == "3"]
        cr = [i for i in idx if str(rows[i].get("ty_gubn")) == "4"]
        if not (len(dr) == 1 and len(cr) == 1 and rows[dr[0]].get("cd_trade") == CMS_TRADE and str(rows[cr[0]].get("cd_acctit")) in AR):
            continue
        d, c = rows[dr[0]], rows[cr[0]]
        if str(d["cd_acctit"]) == CMS_ACCT[0]:
            continue   # 이미 처리된 전표(차변 기타제예금) — 손대지 않음
        if str(d["cd_acctit"]) != BANK_ACCT[0]:
            need.append(f"{k} 차변 계정 {d['cd_acctit']} — 사람 확인")
            continue
        todo.append((dr[0], "cd_acctit", BANK_ACCT[0], CMS_ACCT[1], f"{k} 차변 보통예금→기타제예금"))
        t = c.get("cd_trade")
        if t not in last:
            need.append(f"{k} 거래처 이전 입금 줄 없음 — 계정·부서 사람 확인")
            continue
        L = last[t]
        if L is None:
            need.append(f"{k} 거래처 최근 입금일에 계정·부서가 둘 이상 — 사람 확인")
            continue
        if str(c["cd_acctit"]) != str(L["cd_acctit"]):
            todo.append((cr[0], "cd_acctit", str(c["cd_acctit"]), AR[str(L["cd_acctit"])], f"{k} 대변 {c['nm_acctit']}→{L['nm_acctit']}"))
        if str(c.get("cd_dept") or "") != str(L["cd_dept"]):
            todo.append((cr[0], "cd_dept", str(c.get("cd_dept") or ""), str(L["cd_dept"]), f"{k} 부서 → {L['nm_dept']}"))
    return todo, need


def selftest():
    R = [{"da_date": "20261101", "no_acct": 1, "ty_gubn": "4", "cd_acctit": "11200", "cd_trade": "T1", "cd_dept": "00000001", "nm_dept": "A(인센)", "nm_acctit": "외상매출금(인센)"},
         {"da_date": "20261202", "no_acct": 5, "ty_gubn": "3", "cd_acctit": "10300", "cd_trade": CMS_TRADE},
         {"da_date": "20261202", "no_acct": 5, "ty_gubn": "4", "cd_acctit": "10800", "cd_trade": "T1", "cd_dept": None, "nm_acctit": "외상매출금"},
         {"da_date": "20261202", "no_acct": 6, "ty_gubn": "3", "cd_acctit": "10400", "cd_trade": CMS_TRADE},
         {"da_date": "20261202", "no_acct": 6, "ty_gubn": "4", "cd_acctit": "10800", "cd_trade": "T9", "cd_dept": None, "nm_acctit": "외상매출금"}]
    todo, need = plan_fix(R, "202612")
    assert [(t[0], t[1], t[3]) for t in todo] == [(1, "cd_acctit", "104"), (2, "cd_acctit", "112"), (2, "cd_dept", "00000001")], todo
    assert need == [], need   # 6번은 차변 기타제예금 = 이미 처리 → 건너뜀
    R2 = R + [{"da_date": "20261101", "no_acct": 2, "ty_gubn": "4", "cd_acctit": "10800", "cd_trade": "T1", "cd_dept": "00001000", "nm_dept": "A", "nm_acctit": "외상매출금"}]
    todo, need = plan_fix(R2, "202612")
    assert [(t[0], t[1]) for t in todo] == [(1, "cd_acctit")] and len(need) == 1, (todo, need)   # 같은 날 계정 둘 → 사람 확인
    print("selftest 통과")


def set_dept(sa, i, code):
    """부서(cd_dept)는 표에서 숨은 칸 → 그 줄 '관리'(gj_gubun) 칸 가운데를 눌러 오른쪽 관리항목의 부서 칸에 코드 → 코드도움 창 확인(2026-12-08 확인).
    마우스 위치는 mouseToIndex 로 칸 가운데를 찾는다(칸 위쪽 끝을 누르면 한 줄 어긋남)."""
    sa.evaluate(f"()=>Grids.getActiveGrid().setCurrent({{dataRow:{i}, column:'gj_gubun'}})"); sa.wait_for_timeout(800)
    xy = sa.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); const hit=[]; for(let y=2;y<1500;y+=2)for(let x=2;x<3000;x+=10){{const r=g.mouseToIndex(x,y);
        if(r&&r.dataRow==={i}&&r.fieldName==='gj_gubun') hit.push([x,y])}} if(!hit.length) return null; const xs=hit.map(h=>h[0]), ys=hit.map(h=>h[1]);
        return [(Math.min(...xs)+Math.max(...xs))/2,(Math.min(...ys)+Math.max(...ys))/2]}}""")
    if not xy:
        raise W.Stop(f"{i}번 줄 관리 칸 위치 없음")
    sa.locator("#sabk0102GridTop").click(position={"x": xy[0], "y": xy[1]}); sa.wait_for_timeout(1500)
    if sa.evaluate("()=>Grids.getActiveGrid().getCurrent().dataRow") != i:
        raise W.Stop(f"{i}번 줄이 안 골라짐 — 안 쓰고 멈춤")
    f = sa.locator("span.fakeinput:visible", has_text="부서코드, 부서명으로 검색")
    if f.count() != 1:
        raise W.Stop(f"부서 칸 {f.count()}개 (이미 부서가 있으면 이 글자가 안 보임) — 안 쓰고 멈춤")
    f.first.click(); sa.wait_for_timeout(600)
    sa.keyboard.type(code, delay=60); sa.wait_for_timeout(800); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    b = sa.get_by_role("button", name=re.compile(r"^확인\(enter\)$")).filter(visible=True)
    if b.count() == 1:   # 코드도움 창(코드 하나 맞으면 한 줄) → 확인
        b.first.click(); sa.wait_for_timeout(2500)
    elif b.count() > 1:
        raise W.Stop("확인 버튼 여럿 — 사람 확인")


def step_fix(c, ym, apply, log):
    sa = W.open_slip(c); sa.bring_to_front()
    today = datetime.date.today()
    end = "1231" if ym < f"{today:%Y%m}" else f"{today:%m%d}"
    hist = json.load(open(HIST, encoding="utf-8")) if os.path.exists(HIST) else []
    rows = W.show_period(sa, ym[4:] + "01", end)
    hrows = [r for r in hist if r.get("da_date")] + [r for r in rows if r.get("da_date")]
    todo, need = plan_fix(rows, ym, hrows)
    log(f"고칠 칸 {len(todo)}, 사람 확인 {len(need)}")
    for t in todo:
        log(f"  {t[4]}")
    for n in need:
        log(f"  확인필요: {n}")
    if not apply or not todo:
        return
    for i, col, old, new, msg in todo:
        if col == "cd_dept":
            set_dept(sa, i, new)
        else:
            W.edit(sa, i, col, old, new)
        log(f"  고침: {msg}")
    rows = W.show_period(sa, ym[4:] + "01", end)
    left, need2 = plan_fix(rows, ym, [r for r in hist if r.get("da_date")] + [r for r in rows if r.get("da_date")])
    log(f"재조회: 남은 고칠 칸 {len(left)}" + ("" if not left else " " + "; ".join(t[4] for t in left)))


HIST = os.path.join(HERE, "debug_explore", "세무포털", "일반전표_세무법인역삼_본점.json")   # 7월~ 기록(계정·부서 배우기)


# ── 세무포털 받기 (화면지도 36: 결제관리→통합조회→월별조회 paylist020) ──
def step_download(c, ym, log):
    pg = [x for x in c.pages if "semuportal.com" in x.url]
    if len(pg) != 1:
        raise W.Stop(f"세무포털 탭 {len(pg)}개 — 하나만 열고 로그인")
    pg = pg[0]
    pg.goto("https://www.semuportal.com/cms/payment/pay/paylist020.do"); pg.wait_for_timeout(3000)
    if pg.locator("input[type=password]").count() or "paylist020" not in pg.url:
        raise W.Stop("세무포털 로그인 화면 — 사람이 로그인")
    pg.select_option("select[name=searchYear]", ym[:4]); pg.select_option("select[name=searchMonth]", ym[4:])
    pg.evaluate("doSearch()"); pg.wait_for_load_state(); pg.wait_for_timeout(3000)
    with pg.expect_download(timeout=30000) as d:
        pg.evaluate("downloadExcel()")
    f = os.path.join(WORK, f"월별조회_{ym}_{d.value.suggested_filename}")
    d.value.save_as(f)
    log(f"세무포털 월별조회 받음: {os.path.basename(f)}")
    return f


def read_gl(c, log):
    """본점 일반전표 7/1(기수 시작)~오늘 → rows, HIST 로 저장(다음 달 계정·부서 배우기)."""
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0701", f"{datetime.date.today():%m%d}")   # shortcut: 기수 7월 시작 가정(4기 2026.07~2027.06), 기수가 바뀌면 시작일을 기수에서 읽게
    json.dump(rows, open(HIST, "w", encoding="utf-8"), ensure_ascii=False)
    log(f"본점 일반전표 {len(rows)}줄 읽음")
    return sa, rows


def today_file(pat):
    """오늘 만든 파일 중 가장 새것(없으면 None) — --apply 가 미리보기 자료를 다시 쓰게(시간 단축 2026-12-09)."""
    fs = [f for f in glob.glob(pat) if datetime.date.fromtimestamp(os.path.getmtime(f)) == datetime.date.today()]
    return max(fs, key=os.path.getmtime) if fs else None


def make_upload(xls, log):
    import subprocess
    r = subprocess.run([sys.executable, "-I", os.path.join(HERE, "semuportal_cms_upload_axtax.py"), xls, "--gl", HIST],
                       capture_output=True, text=True, encoding="utf-8")
    log(r.stdout.strip())
    if r.returncode:
        raise W.Stop("업로드 파일 만들기 실패: " + r.stderr.strip()[-300:])
    m = re.search(r"\] (.+?_위하고업로드\.xls)", r.stdout)
    return m.group(1) if m else None   # None = 올릴 줄 없음


# ── 통장(SAAC0107) — 구분 2.엑셀, 금융거래처 98006 cms 이체 ──
def bank_tab(sa):
    m = re.search(r"/account/([A-Z]{4}\d{4})", sa.url).group(1)
    if m != "SAAC0107":
        sa.evaluate(f"() => {{ location.hash = location.hash.replace('{m}', 'SAAC0107'); }}"); sa.wait_for_timeout(8000)
    ok = sa.locator("button#confirm:visible")
    if ok.count():   # '조회조건에 맞는 데이터가 없습니다' 안내
        ok.first.click(); sa.wait_for_timeout(800)
    gb = sa.locator("div.fakebutton:visible", has_text="리스트 열기")
    gx = sa.get_by_text(re.compile(r"^\d\.\s+(은행|엑셀)$")).filter(visible=True).first.bounding_box()["x"]
    gb.nth(min(range(gb.count()), key=lambda k: abs(gb.nth(k).bounding_box()["x"] - gx))).click(); sa.wait_for_timeout(1000)
    sa.locator("div:visible").filter(has_text=re.compile(r"^2\.\s+엑셀$")).last.click(); sa.wait_for_timeout(1000)
    sa.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sa.wait_for_timeout(5000)
    ok = sa.locator("button#confirm:visible")
    if ok.count():
        ok.first.click(); sa.wait_for_timeout(800)
    acc = sa.locator("select").first.inner_text() if sa.locator("select").count() else ""
    if "cms 이체" not in acc:
        raise W.Stop("통장 2.엑셀 계좌에 cms 이체가 없음 — 멈춤")


def step_upload(sa, f, log):
    bank_tab(sa)
    sa.locator("button#collect:visible").first.click(); sa.wait_for_timeout(1500)
    sa.locator("li:visible, a:visible, button:visible").filter(has_text=re.compile(r"^\s*엑셀서식 불러오기\s*$")).last.click(); sa.wait_for_timeout(2500)
    dlg = sa.locator("[class*=Dialog]:visible").filter(has_text="통장 엑셀 업로드").last
    dlg.locator("input[type=file]").set_input_files(f); sa.wait_for_timeout(3000)
    dlg.get_by_text(re.compile("은행코드, 은행명으로 검색")).first.click(); sa.wait_for_timeout(600)
    sa.keyboard.type("98006", delay=80); sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
    b = sa.get_by_role("button", name=re.compile(r"^확인\(enter\)$"))
    ys = [b.nth(i).bounding_box()["y"] for i in range(b.count())]
    if len(ys) == 2:   # 계좌 코드도움 창(위) 확인 — 아래 것은 업로드 창 확인이라 누르면 안 됨
        b.nth(ys.index(min(ys))).click(); sa.wait_for_timeout(1500)
    if "cms 이체" not in dlg.inner_text():
        raise W.Stop("업로드 창 금융기관이 cms 이체 아님 — 멈춤(취소 안 함, 사람 확인)")
    b = sa.get_by_role("button", name=re.compile(r"^확인\(enter\)$"))
    if b.count() != 1:
        raise W.Stop(f"업로드 창 확인 버튼 {b.count()}개 — 멈춤")
    b.first.click(); sa.wait_for_timeout(3000)
    d = sa.locator("[class*=Dialog]:visible").filter(has_text="불러오기 방법선택").last
    d.get_by_text("기존 업로드한 데이터는 삭제하지 않고 현재 엑셀 데이터만 추가로 반영하기").first.click(); sa.wait_for_timeout(800)
    if d.evaluate("e=>[...e.querySelectorAll('input[type=radio]')].map(r=>r.checked)") != [False, True]:
        raise W.Stop("'추가로 반영하기'가 안 골라짐 — 멈춤")
    d.locator("button:visible", has_text=re.compile(r"^\s*엑셀서식불러오기\s*$")).last.click()
    for _ in range(60):
        sa.wait_for_timeout(2000)
        if "저장하고 있습니다" not in sa.locator("body").inner_text():
            break
    log("통장 엑셀서식 불러오기 끝(추가로 반영)")


def step_send(sa, apply, log):
    import wehago_autoslip_send_axtax as au
    bank_tab(sa)
    au.bank_filter(sa, "가능")
    ok = sa.evaluate(au.BANK_ROWS, "1") or []
    au.bank_filter(sa, "중복")
    dup = sa.evaluate(au.BANK_ROWS, "4") or []
    log(f"통장 cms 이체: 가능 {len(ok)}줄, 중복 {len(dup)}줄(중복은 이미 확정된 줄과 같음 — 안 보냄, 사용자 2026-12-08)")
    if not apply or not ok:
        return
    au.bank_filter(sa, "가능")
    ok = sa.evaluate(au.BANK_ROWS, "1") or []
    sa.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); ids.forEach(i=>g.checkRow(i,true,false,true))}", [r["i"] for r in ok])
    if sa.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length") != len(ok):
        raise W.Stop("체크 수가 가능 줄 수와 다름 — 멈춤")
    sa.locator("button#TRANSDATA:visible").click()
    au.click_dialog(sa, r"^\s*확인\s*$"); au.click_dialog(sa, r"^\s*전표전송\(Tab\)\s*$"); au.click_dialog(sa, r"^\s*확인\s*$")
    sa.wait_for_timeout(2000)
    au.bank_filter(sa, "가능")
    log(f"전표전송 {len(ok)}줄 → 남은 가능 {len(sa.evaluate(au.BANK_ROWS, '1') or [])}")



def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="YYYY-MM")
    ap.add_argument("--step", choices=["all", "download", "upload", "send", "fix"], default="all")
    ap.add_argument("--file", help="받아 둔 세무포털 월별조회 xls (받기 건너뜀)")
    ap.add_argument("--apply", action="store_true", help="쓰기(업로드·전송·고치기)")
    ap.add_argument("--fresh", action="store_true", help="--apply 때 오늘 미리보기 자료를 쓰지 않고 새로 받기·읽기")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.month:
        ap.error("--month YYYY-MM")
    ym = a.month.replace("-", "")
    os.makedirs(WORK, exist_ok=True)
    logf = open(os.path.join(WORK, f"결과_{ym}_{datetime.datetime.now():%m%d_%H%M}.txt"), "w", encoding="utf-8")
    log = lambda s: (say(s), logf.write(s + "\n"), logf.flush())
    log(f"세무법인역삼 외상매출금 {a.month} — {a.step} {'실제' if a.apply else '미리보기'}")
    t0 = T = time.time()

    def lap(name):   # 단계별 걸린 시간 — 다음 단축 근거
        nonlocal T
        log(f"  [시간] {name} {time.time() - T:.0f}초"); T = time.time()
    try:
        run(a, ym, log, lap)
    finally:
        log(f"[시간] 전체 {time.time() - t0:.0f}초")


def run(a, ym, log, lap):
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        if a.step == "fix":
            return step_fix(c, ym, a.apply, log)
        if a.step == "send":
            sa = W.open_slip(c); return step_send(sa, a.apply, log)
        reuse = a.apply and not a.fresh and a.step == "all"
        xls = a.file or (reuse and today_file(os.path.join(WORK, f"월별조회_{ym}_*.xls")))
        if xls and not a.file:
            log(f"오늘 받은 월별조회 다시 씀: {os.path.basename(xls)} (--fresh = 새로 받기)")
        xls = xls or step_download(c, ym, log)
        lap("세무포털 받기")
        if reuse and today_file(HIST):
            log("오늘 읽은 일반전표(HIST) 다시 씀 (--fresh = 새로 읽기)")
            sa = W.open_slip(c); sa.bring_to_front()
        else:
            sa, _ = read_gl(c, log)
        lap("일반전표 읽기")
        up = make_upload(xls, log)
        lap("업로드 파일")
        if a.step == "download":
            return
        if not a.apply:
            step_send(sa, False, log); lap("통장 상태")
            return log("미리보기 끝 — 올릴 파일·통장 상태를 보고 '실제' 라고 하면 --apply")
        if up:
            step_upload(sa, up, log); lap("통장 불러오기")
        step_send(sa, True, log); lap("전송")
        if a.step == "all":
            step_fix(c, ym, True, log); lap("일반전표 고치기·재조회")
    log("끝")


if __name__ == "__main__":
    main()
