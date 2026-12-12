"""도화구조 주민세(종업원분) → 위택스 일괄신고서식 엑셀 작성 (위하고 조회만, 위택스 신고는 사람).

python -I dohwa_jumin_wetax_axtax.py --month 2026-11 [서식.xlsx]
  서식을 주면 작업폴더 서식 폴더에 복사해 두고(다음 달부터 생략 가능), 결과는 바탕화면 `<서식이름>_도화구조_YYYYMM.xlsx`.
  위택스가 서식 버전을 올리면(행정구역 개편 등) 새 서식을 다시 받아 넣는다.
  ① 위하고 SWBU0119 신고내역에서 그 달 줄 상세(read_jumin) — 인원·급여지급일·과세·비과세·세액
  ② 지난 11개월 = 같은 해 달은 신고내역 줄 상세 과세급여(실제 신고값), 전년 달은 '급여현황' 탭 과세급여(am_pay) 합(사람별 자료는 안 남김).
     급여현황은 그 달 읽기 증명·차이 보고에도 씀.
  ③ 서식 6행에 한 줄(5행 예제의 서식·선택목록 복사), 7행 아래 빈 줄 삭제 → 같은 폴더에 새 파일 _도화구조_YYYYMM.xlsx
  ④ 다시 열어 읽은 값과 대조, 세액 = 과세×0.5% 10원 미만 절사 = 위하고 세액 인지 확인. 화면지도 섹션 26.
"""
import sys, os, copy, glob, shutil, argparse, time
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
from dohwa_payroll_check_axtax import read_jumin, FIRM
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP

SHEET = "주민세 종업원분"
TPL_DIR = r"C:\hometax-axtax\서식"
OUT_DIR = os.path.join(os.path.expanduser("~"), "Desktop")
T0 = time.time()


def tick(msg):
    print(f"[{time.time() - T0:5.0f}초] {msg}", flush=True)


def pick_template(form):
    """서식 경로 정하기. 받은 원본은 서식 폴더에 보관(2026-12-07 바탕화면 원본이 작업 중 없어져 결과 파일을 서식으로 다시 써야 했음)."""
    if form and not os.path.basename(form).startswith("주민세 종업원분 일괄신고서식_") :
        raise SystemExit("서식 파일 이름이 '주민세 종업원분 일괄신고서식_...' 이 아님 — 확인")
    os.makedirs(TPL_DIR, exist_ok=True)
    if form and f"_{FIRM}_" not in os.path.basename(form):
        keep = os.path.join(TPL_DIR, os.path.basename(form))
        if os.path.abspath(form) != os.path.abspath(keep):
            shutil.copy2(form, keep)
        return keep
    have = sorted(glob.glob(os.path.join(TPL_DIR, "주민세 종업원분 일괄신고서식_*.xlsx")))
    if not have:
        raise SystemExit("보관된 서식 없음 — 위택스에서 받은 서식 파일을 인자로 주세요")
    return have[-1]                                   # 이름 끝 날짜(버전)가 가장 큰 것


def check_closed(path):
    """결과 파일이 엑셀에 열려 있으면 위하고 읽기 전에 멈춤(읽고 나서 저장 실패하면 시간만 버림)."""
    if os.path.exists(path):
        try:
            open(path, "r+b").close()
        except PermissionError:
            raise SystemExit(f"결과 파일이 엑셀에 열려 있음 — 닫고 다시: {path}")


def close_news(main_pg):
    """로그인 직후 'WEHAGO 소식' 창(mainDialog2)이 급여 버튼을 가림(2026-12-07). 그 창의 '닫기'만 누름."""
    d = main_pg.locator("[class*=mainDialog2]:visible")
    if d.count() and "WEHAGO 소식" in d.first.inner_text():
        main_pg.locator("[class*=mainDialog2] button", has_text="닫기").last.click(); main_pg.wait_for_timeout(1000)
ROW = 6                      # 서식: 1~5행 안내·머리·예제, 6행부터 자료
MONTH_COLS = ["AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK"]   # 1~11개월 전


def months_back(y, m, k):
    t = y * 12 + (m - 1) - k
    return f"{t // 12}{t % 12 + 1:02d}"


def read_paytab(sa, fr, to):
    """급여현황 탭(이미 SWBU0119 화면) 조회기간 fr~to(YYYYMM) → {YYYYMM: (과세, 비과세)} 합. 사람별 줄은 버림."""
    sa.get_by_text("급여현황", exact=True).first.click(); sa.wait_for_timeout(3000)
    q = """() => [...document.querySelectorAll('div.period_wrap span.fakeinput')].filter(e=>e.getBoundingClientRect().width>0)"""
    pos = sa.evaluate(q + ".map(e=>{const b=e.getBoundingClientRect();return [b.left+b.width/2,b.top+b.height/2]})")
    if len(pos) != 2:
        raise SystemExit(f"급여현황 조회기간 칸 {len(pos)}개 — 멈춤")
    for (x, y), v in zip(pos, (fr, to)):
        sa.mouse.click(x, y); sa.wait_for_timeout(400); sa.keyboard.type(v); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    shown = [s.replace(".", "") for s in sa.evaluate(q + ".map(e=>e.innerText.trim())")]
    if shown != [fr, to]:
        raise SystemExit(f"조회기간이 안 들어감: {shown}")
    with sa.expect_response(lambda r: "/swbu0119/tab4/" in r.url, timeout=20000) as rr:
        sa.locator("button:visible", has_text="조회").last.click()
    sa.wait_for_timeout(2000)
    rows = rr.value.json().get("tab4") or []
    if not rows:
        raise SystemExit("급여현황 줄 0개 — 멈춤")
    out, t = {}, fr
    while True:
        out[t] = tuple(round(sum(float(x.get(f"{k}_{t}") or 0) for x in rows)) for k in ("am_pay", "am_freepay"))
        if t == to:
            return out
        y, m = int(t[:4]), int(t[4:])
        t = months_back(y, m, -1)


def read_filed(sa, yms):
    """SWBU0119 신고내역 화면(열려 있음)에서 줄 i 를 클릭해 상세 am_taxpay. 줄 순서 = 1월부터(목록에 1~당월이 차례로 있음 — 상세 ym_report 로 확인)."""
    dpr = sa.evaluate("devicePixelRatio"); box = sa.locator("canvas:visible").first.bounding_box()
    out = {}
    for ym in yms:
        i = int(ym[4:]) - 1
        with sa.expect_response(lambda r: "swbu0119" in r.url.lower() and "detail" in r.url, timeout=15000) as rr:
            sa.mouse.click(box["x"] + 80, box["y"] + (35 + 35 * (i + 0.5)) / dpr)
        sa.wait_for_timeout(2500)
        right = rr.value.json().get("right") or []
        if len(right) != 1 or str(right[0].get("ym_report")) != ym:
            raise SystemExit(f"신고내역 {ym} 줄 상세가 아님 — 멈춤")
        out[ym] = round(float(right[0]["am_taxpay"]))
    return out


def read_wehago(y, m):
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_pg = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
        close_news(main_pg)
        sa, why = open_screen(c, main_pg, FIRM, FIRM)
        if not sa:
            raise SystemExit(why)
        tick("위하고 급여 SmartA 열림")
        try:
            det = read_jumin(sa, y, m)                       # 화면 열기 + 목록 순서 확인(그 달 줄 하나)
            # 지난 달 = 실제 신고한 값(신고내역 줄 상세), 사용자 결정 2026-12-07. 목록은 위하고 연도(그 해)만 보임.
            # read_jumin 은 매번 nav 하는데 같은 주소면 목록을 다시 안 불러옴 → 여기선 열린 화면에서 줄만 차례로 클릭.
            same = [months_back(y, m, k) for k in range(1, 12) if months_back(y, m, k)[:4] == str(y)]
            filed = read_filed(sa, same)
            tick(f"신고내역 {len(same) + 1}달 읽음")
            sa.wait_for_timeout(3000)                       # 연속 조회 사이 쉼
            tab = read_paytab(sa, months_back(y, m, 11), f"{y}{m:02d}")
            tick("급여현황 읽음")
        finally:
            sa.close()
    ym = f"{y}{m:02d}"
    w = dict(ym=ym, dt_pay=str(det["dt_pay"])[:8], cnt=float(det["cnt_emp"]), tax=round(float(det["am_taxpay"])),
             free=round(float(det["am_taxfreepay"])), amt=round(float(det["am_emp"])),
             gu=f'{det["nm_si"]} {det["nm_gu"]}', dong=det["nm_dong"])
    if tab[ym] != (w["tax"], w["free"]):            # 같은 달을 두 화면에서 읽어 읽기 자체를 증명
        raise SystemExit("신고내역 과세·비과세 ≠ 급여현황 같은 달 — 멈춤")
    pms = [months_back(y, m, k) for k in range(1, 12)]
    w["prev"] = [filed.get(pm, tab[pm][0]) for pm in pms]
    w["src"] = ["신고내역" if pm in filed else "급여현황" for pm in pms]
    w["diff"] = {pm: round(filed[pm] / tab[pm][0], 4) for pm in filed if filed[pm] != tab[pm][0]}   # 신고 뒤 급여가 바뀐 달
    return w


def fill(src, dst, w):
    wb = openpyxl.load_workbook(src)
    ws, lst = wb[SHEET], wb["신고가능 사업소목록"]
    biz = [r for r in lst.iter_rows(min_row=2, values_only=True) if r[0]]
    if len(biz) != 1:
        raise SystemExit(f"신고가능 사업소목록 줄 {len(biz)}개 — 사람 확인")
    _, _, bno, ser, zipc, addr, gu, dong = [str(v or "").strip() for v in biz[0]]
    if gu != w["gu"] or dong != w["dong"]:
        raise SystemExit(f"사업소 목록 관할·행정동이 위하고와 다름 — 멈춤")
    for c in ws[5]:                                  # 5행 예제의 서식 그대로
        d = ws.cell(ROW, c.column); d._style = copy.copy(c._style)
    for dv in ws.data_validations.dataValidation:    # 선택목록도 6행에
        for rng in list(dv.sqref.ranges):
            if rng.min_row == 5:
                dv.sqref.add(rng.coord.replace("5", str(ROW)))
    v = dict(A=1, B=bno, C=ser, D=zipc, E=addr, F=gu, G=dong, J=int(w["ym"]), K=int(w["dt_pay"]),
             L="해당없음", M="해당없음", N="해당없음", O=0, P="해당없음", Q=w["cnt"], R=0,
             S=w["tax"], T=0, U=0, V=0, W=w["free"], X=0, Y=0, Z=0)
    # 위택스는 수식 결과(캐시값)를 읽는데 openpyxl 저장본엔 없음 → 2026-12-07 '지방자치단체코드·행정동코드 필수값' 오류. 행정구역 시트에서 찾아 값으로 넣음.
    rg = list(wb["행정구역"].iter_rows(min_row=2, values_only=True))
    hc = [r[1] for r in rg if r[0] == gu]
    ic = [r[5] for r in rg if r[3] == gu and r[4] == dong]
    if len(hc) != 1 or len(ic) != 1:
        raise SystemExit(f"행정구역 시트에서 코드 {len(hc)}·{len(ic)}개 — 멈춤")
    v.update(H=str(hc[0]).strip(), I=str(ic[0]).strip())
    v.update(zip(MONTH_COLS, w["prev"]))
    v.update({openpyxl.utils.get_column_letter(i): 0 for i in range(38, 50)})   # AL~AW 직전연도 월평균 종업원수(공제 없음)
    for k, x in v.items():
        ws[f"{k}{ROW}"] = x
    if ws.max_row > ROW:
        ws.delete_rows(ROW + 1, ws.max_row - ROW)    # 안내: 불필요한 행은 행삭제
    wb.save(dst)
    return v


def verify(dst, v, w, src):
    wb, tp = openpyxl.load_workbook(dst), openpyxl.load_workbook(src)
    ws, tw = wb[SHEET], tp[SHEET]
    bad = [k for k, x in v.items() if ws[f"{k}{ROW}"].value != x]
    if ws.max_row != ROW: bad.append(f"끝 행 {ws.max_row}")
    # 받은 서식과 구조 대조(위택스는 '양식이 바뀌면 오류') — 시트·1~5행·이름정의·병합·다른 시트 크기
    if wb.sheetnames != tp.sheetnames: bad.append("시트 목록")
    if any(ws.cell(r, c).value != tw.cell(r, c).value for r in range(1, 6) for c in range(1, 50)): bad.append("1~5행")
    if sorted(wb.defined_names.keys()) != sorted(tp.defined_names.keys()): bad.append("이름정의")
    if {str(x) for x in ws.merged_cells.ranges} != {str(x) for x in tw.merged_cells.ranges}: bad.append("병합")
    if any(wb[n].max_row != tp[n].max_row for n in tp.sheetnames if n != SHEET): bad.append("다른 시트 크기")
    if any(ws[f"{c}{ROW}"].number_format != tw[f"{c}5"].number_format for c in "BCDEJK"): bad.append("칸 형식")
    if any(str(ws[f"{c}{ROW}"].value).startswith("=") for c in "HI"): bad.append("H·I 가 수식")
    if w["tax"] * 5 // 1000 // 10 * 10 != w["amt"]: bad.append("세액≠과세×0.5%")
    dv = {r.coord for d in ws.data_validations.dataValidation for r in d.sqref.ranges}
    if not {f"{c}{ROW}" for c in "FGLMNP"} <= dv: bad.append("선택목록")
    return bad


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("form", nargs="?"); ap.add_argument("--month", required=True)
    a = ap.parse_args()
    y, m = map(int, a.month.split("-"))
    src = pick_template(a.form)
    dst = os.path.join(OUT_DIR, os.path.splitext(os.path.basename(src))[0] + f"_{FIRM}_{y}{m:02d}.xlsx")
    check_closed(dst)
    tick(f"서식: {src}")
    w = read_wehago(y, m)
    v = fill(src, dst, w)
    bad = verify(dst, v, w, src)
    tick("저장·재검사 끝")
    print("저장:", dst)
    print("인원", w["cnt"], "| 지급일", w["dt_pay"], "| 과세 자리수", len(str(w["tax"])), "| 지난 11개월 자리수", [len(str(x)) for x in w["prev"]])
    print("지난 달 출처:", dict(zip(MONTH_COLS, w["src"])))
    print("신고내역 ≠ 급여현황 (비율):", w["diff"])
    print("재검사:", "통과" if not bad else f"틀림 {bad}")
    if bad:
        os.replace(dst, dst.replace(".xlsx", "_오류확인필요.xlsx")); sys.exit(1)
