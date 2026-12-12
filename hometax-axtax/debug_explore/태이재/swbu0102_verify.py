# SWBU0102 지급월 재조회 → 사람마다 상세(귀속·지급일·지급총액·소득세·지방세)를 업로드 파일과 대조 + SWBU0101 등록 중복 검사. 읽기만, 금액은 안 찍음.
# 소득세·지방세는 위하고가 기능 > 절사여부(10원 미만 버림)로 다시 계산 → 파일 값의 10원 미만 버린 값과 비교 (2026-12-10 확인)
# 사용: python -I swbu0102_verify.py 11 업로드.xls [추가업로드.xls ...]
import sys, os, re, json, tempfile
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
from dohwa_payroll_upload_axtax import excel_convert
import dohwa_payroll_check_axtax as dc
dc.MARK.setdefault("SWBU0102", "사업소득자료입력"); dc.MARK.setdefault("SWBU0101", "사업소득자등록")
m, paths = int(sys.argv[1]), sys.argv[2:]   # 업로드 파일 여러 개(나중에 추가로 올린 것 포함)
dig = lambda s: re.sub(r"\D", "", str(s or ""))
want = {}
for path in paths:
    x = os.path.join(tempfile.mkdtemp(), "u.xlsx"); excel_convert(os.path.abspath(path), x, 51)
    ws = openpyxl.load_workbook(x).active
    want.update({dig(ws.cell(r, 5).value): dict(name=str(ws.cell(r, 4).value), ym=dig(ws.cell(r, 2).value), dt=dig(ws.cell(r, 3).value),
            pay=round(float(ws.cell(r, 10).value)), tax=round(float(ws.cell(r, 12).value or 0)), loc=round(float(ws.cell(r, 13).value or 0)))
            for r in range(4, ws.max_row + 1) if ws.cell(r, 4).value})
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    try:
        reg = []
        sa.on("response", lambda r: reg.append(r) if "swbu0101/tab1" in r.url else None)
        dc.nav(sa, "SWBU0101"); sa.wait_for_timeout(3000)
        L = reg[-1].json()["tab1_data"]
        json.dump(L, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "SWBU0101_검사때.json"), "w", encoding="utf-8"), ensure_ascii=False)
        dc.nav(sa, "SWBU0102")
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
        with sa.expect_response(lambda r: "swbu0102/left1" in r.url, timeout=15000) as rr:
            sa.get_by_role("button", name="조회", exact=True).click()
        sa.wait_for_timeout(2500)
        left = rr.value.json()["left"]
        dpr = sa.evaluate("devicePixelRatio")
        bad = []
        got = {}
        def step(act):
            try:
                with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr:
                    act()
            except Exception:
                return False   # 끝 줄이면 응답 없음
            sa.wait_for_timeout(500)
            got[re.search(r"cd_buemp=(\d+)", dr.value.url).group(1)] = dr.value.json().get("right_down", [])
            return True
        # 화면은 맨 아래(새 입력 줄)로 스크롤돼 있음 → 보이는 첫 줄 클릭 → 위로 끝까지 → 아래로 끝까지 (화면 줄 순서 ≠ 응답 순서라 코드로 모음)
        step(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
        for _ in range(len(left) + 2):
            if not step(lambda: sa.keyboard.press("ArrowUp")): break
        for _ in range(len(left) + 2):
            if len(got) == len(left) or not step(lambda: sa.keyboard.press("ArrowDown")): break
        print(f" 상세 읽음 {len(got)}/{len(left)}")
        for row in left:
            det = got.get(row["cd_buemp"], [])
            w = want.pop(dig(row["no_social"]), None)
            tag = f"코드 {row['cd_buemp'][-3:]}"
            if w is None:
                bad.append(f"{tag} 파일에 없는 사람"); continue
            if len(det) != 1:
                bad.append(f"{tag} 지급줄 {len(det)}개"); continue
            d = det[0]
            for k, ok in (("귀속", d["ym_rvrs"] == w["ym"]), ("지급일", d["ym_pay"] + d["dd_pay"] == w["dt"]),
                          ("이름", re.sub(r"\s", "", row["nm_krname"]) == w["name"]), ("지급총액", round(d["am_pay"]) == w["pay"]),
                          ("소득세", round(d["am_income"]) == w["tax"] // 10 * 10), ("지방세", round(d["am_inhabit"]) == w["loc"] // 10 * 10)):
                if not ok:
                    bad.append(f"{tag} {k}" + (f"(위하고−파일 {round(d['am_inhabit']) - w['loc']}원, 위하고 끝자리 {round(d['am_inhabit']) % 10})" if k == "지방세" else ""))
            sa.wait_for_timeout(300)
        if want:
            bad.append(f"위하고에 없는 파일 사람 {len(want)}명")
        names = {}
        for r in L:
            names.setdefault(re.sub(r"\s", "", r["nm_krname"]) + dig(r["no_social"]), []).append(r["cd_buemp"])
        dup = [v for v in names.values() if len(v) > 1]
        print(f"지급 {m}월: 위하고 {len(left)}명, 대조 → {'전부 같음' if not bad else '다름 ' + str(bad)}")
        print(f"사업소득자등록 {len(L)}명, 같은 이름+주민번호 중복 {len(dup)}건, 새 코드: {sorted(r['cd_buemp'][-3:] for r in L if r['cd_buemp'] > '0000000168')}")
    finally:
        sa.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "verify_끝.png"))
        sa.close()
