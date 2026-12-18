# -*- coding: utf-8 -*-
"""결산자료 확인 — 사람이 보내 준 앞 달 결산자료입력 엑셀을 본보기로 N월 파일을 만들고, 위하고·홈택스와 대조한다 (조회만).

사용:  python -I settlement_check_axtax.py "본보기.xlsx" [--month 11] [--firm 경상농산] [--skip-hometax] [--selftest]
  --month 생략 = 오늘 기준 지난달. --firm 생략 = 파일 이름 첫 낱말. 사업자번호 = 김은정 부가세신고 거래처.xlsx(C 상호 / D 번호).
흐름 (화면지도 섹션 32):
  1) 위하고 SmartA 회계 → SACL0101 결산자료입력, 기간 끝 월 N → 조회 → '매출원가코드 및 계정과목' 창은
     서버 설정(common/wongacfg)이 빈 목록일 때만 '확인'(사용자 허락 2026-12-07), 아니면 멈춤 → 그리드 39줄 안팎 읽기.
     이어서 매입매출장(SABK0116) 응답(card_cash_match `query_wehago`).
  2) 홈택스 전자(세금)계산서 합계표조회: 분기 묶음(1기 예정+확정·2기 예정) + 남은 달 월별 → 16번(월별 44번 대신).
     위하고와 다른 기간만 월별로 다시 조회. 카드(상·하반기)·현금영수증(전체)은 hometax_axtax.py 명령.
     ★같은 아이디로 다른 곳(엣지 등)에서 홈택스 쓰면 이쪽이 끊김 → 시작 전에 말한다. 결과는 한 건씩 저장, 같은 날 이어하기.
  3) 새 파일: 줄 = 위하고 그리드, B·C·D = 결산분개·결산정리사항·결산금액, 그 밖 칸(E~)·수식은 과목 이름으로 자리를 옮겨 복사.
     'N월분' 글자·제목 조회일만 바꿈. 바탕화면 `상호 N월 귀속 결산자료입력_YYYYMMDD.xlsx`(있으면 _HHMM), '홈택스대조' 시트.
  4) 재검사: 저장본↔위하고 값, 저장본↔본보기(줄 늘고 준 것·수식·글자), 누계가 줄어든 과목, 엑셀 재계산 오류(#REF 등),
     홈택스↔위하고 매입매출장(기간별·유형별), 결산 상품매출·상품매입↔매입매출장 계정, 차이는 계정별로 풀어 보고.
금액은 화면에 자리수만, 전체 값은 파일에만.
"""
import sys, os, re, json, time, random, datetime, argparse, shutil, calendar, subprocess, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # python -I 는 스크립트 폴더를 경로에 안 넣음
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 부가세신고 거래처.xlsx"
DESKTOP = r"C:\Users\admin\Desktop"
HT_OUT = r"C:\Users\admin\Desktop\홈택스_조회결과_결산확인"
LOG_ROOT = os.path.join(HERE, "debug_explore", "결산자료확인")
INV_MENU = "menuAtag_0602050000"          # 세무대리 > 세무대리 공통 > 전자(세금)계산서 합계표조회 (2026-11 개편)
P = "#mf_txppWframe_"
CLSF = {"전자세금계산서": "radioEtxivClsfCd_input_0", "전자계산서": "radioEtxivClsfCd_input_1"}
GUBUN = {"매출": "radio7_input_0", "매입": "radio7_input_1"}
# 위하고 매입매출 유형(ty_mth2) ↔ 홈택스 합계표 (2026-12-07 경상농산: 13·53·54 로 달마다 일치 확인, 나머지는 유형 이름으로 짐작)
TYPES = {("전자세금계산서", "매출"): {11, 12}, ("전자계산서", "매출"): {13},
         ("전자세금계산서", "매입"): {51, 52, 54, 55}, ("전자계산서", "매입"): {53}}
CARD_T, CASH_T = {17, 18, 19}, {22, 23, 24}
YELLOW = PatternFill("solid", fgColor="FFFF00"); BOLD = Font(bold=True)
T0 = time.time()


class Stop(Exception):
    pass


def say(*a):
    print(f"[{int(time.time() - T0)}초]", *a, flush=True)


def dig(v):
    return "같음" if v == 0 else f"{'+' if v > 0 else '-'}{len(str(abs(int(v))))}자리"


def size(v):
    """차이가 아닌 금액 자체의 자릿수 (0 은 '0')"""
    return "0" if not v else f"{'-' if v < 0 else ''}{len(str(abs(int(v))))}자리"


# ---------------- 기간 묶음 ----------------
def plan(n):
    """1~n월을 합계표 분기 묶음 + 남은 달로. [(라벨, 시작월, 끝월, 분기목록값|None)]"""
    out, s = [], 1
    if n >= 6:
        out.append(("1~6월", 1, 6, "1기 (예정+확정)")); s = 7
    elif n >= 3:
        out.append(("1~3월", 1, 3, "1기 예정")); s = 4
    if s == 7 and n == 12:
        out.append(("7~12월", 7, 12, "2기 (예정+확정)")); s = 13
    elif s == 7 and n >= 9:
        out.append(("7~9월", 7, 9, "2기 예정")); s = 10
    out += [(f"{m}월", m, m, None) for m in range(s, n + 1)]
    return out


# ---------------- 본보기 → 새 파일 ----------------
REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def remap_formula(f, rowmap):
    """수식 안 칸 주소의 행 번호를 rowmap(옛 행→새 행)으로 바꾼다. 없는 행을 가리키면 Stop."""
    def sub(m):
        r = int(m.group(4))
        if r not in rowmap:
            raise Stop(f"수식 {f} 이 새 파일에 없는 행 {r} 을 가리킴")
        return f"{m.group(1)}{m.group(2)}{m.group(3)}{rowmap[r]}"
    return REF.sub(sub, f)


def nth_keys(seq):
    """['a','b','a'] → [('a',1),('b',1),('a',2)]"""
    seen = collections.Counter(); out = []
    for k in seq:
        seen[k] += 1; out.append((k, seen[k]))
    return out


def build(tpl_path, grid, old_m, new_m, out_path):
    """본보기 서식·E열 이후·수식은 과목 이름으로 옮기고, B·C·D 는 위하고 값. 돌려줌: (보고 줄들, 옛→새 행)"""
    wb = openpyxl.load_workbook(tpl_path); ws = wb.active
    top = 2   # 1행 제목, 2행 머리
    if [ws.cell(2, c).value for c in range(1, 5)] != ["과목", "결산분개", "결산정리사항", "결산금액(합계)"]:
        raise Stop("본보기 2행 머리가 '과목/결산분개/결산정리사항/결산금액(합계)' 가 아님")
    # 같은 이름 과목(감가상각비·특별상각 아래 차량운반구 등)은 (이름, 몇 번째) 로 맞춘다 — 정희농산 2026-12-07
    rows_tpl = [r for r in range(top + 1, ws.max_row + 1) if ws.cell(r, 1).value]
    old = dict(zip(nth_keys([ws.cell(r, 1).value for r in rows_tpl]), rows_tpl))
    names = nth_keys([g["nm_item"] for g in grid])
    rowmap = {1: 1, 2: 2}
    rowmap.update({r: top + 1 + names.index(k) for k, r in old.items() if k in names})
    lost = [k[0].strip() for k in old if k not in names]
    added = [k[0].strip() for k in names if k not in old]
    extra_cells = {}   # 옛 행의 E열~ 칸(값·수식·서식)
    maxc = ws.max_column
    for r in range(top + 1, ws.max_row + 1):
        cells = [(c, ws.cell(r, c)) for c in range(5, maxc + 1) if ws.cell(r, c).value is not None]
        if cells and r not in rowmap:
            raise Stop(f"본보기 {r}행({(ws.cell(r,1).value or '').strip()})에 계산식·메모가 있는데 위하고에 그 과목이 없음")
        extra_cells[r] = [(c, cell.value, cell._style) for c, cell in cells]
    styles = {r: [ws.cell(r, c)._style for c in range(1, 5)] for r in range(top + 1, ws.max_row + 1)}
    plain = styles[top + 2] if top + 2 in styles else styles[top + 1]
    # 본보기 파일 안에서 3행부터 비우고 다시 씀 (서식을 다른 통합문서로 옮기면 openpyxl 이 깨짐 — 2026-12-07)
    ns, nb = ws, wb
    # 3행 아래 병합(메모 칸 F5:G5 등)은 풀었다가 옮긴 줄에 다시 병합 — 정희농산 2026-12-07
    merges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in list(ws.merged_cells.ranges) if m.min_row > top]
    for r1, c1, r2, c2 in merges:
        if r1 != r2: raise Stop(f"본보기 {r1}~{r2}행에 걸친 병합 칸 — 줄 옮기기 불가")
        if r1 not in rowmap: raise Stop(f"본보기 {r1}행 병합 칸인데 위하고에 그 과목이 없음")
        ws.unmerge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    for r in range(top + 1, max(ws.max_row, top + len(grid)) + 1):
        for c in range(1, maxc + 1):
            ws.cell(r, c).value = None; ws.cell(r, c)._style = plain[0] if c == 1 else ws.cell(r, c)._style
    inv = {v: k for k, v in rowmap.items()}
    for i, g in enumerate(grid):
        r = top + 1 + i
        st = styles.get(inv.get(r), plain)
        for c, v in enumerate([g["nm_item"], g.get("p0") or 0, g.get("p1") or 0, g.get("p2") or 0], 1):
            ns.cell(r, c).value = v; ns.cell(r, c)._style = st[c - 1]
    texts = []
    for r, cells in extra_cells.items():
        for c, v, st in cells:
            if isinstance(v, str) and v.startswith("="):
                v = remap_formula(v, rowmap)
            elif isinstance(v, str) and f"{old_m}월분" in v:
                texts.append(f"{v} → {v.replace(f'{old_m}월분', f'{new_m}월분')}")
                v = v.replace(f"{old_m}월분", f"{new_m}월분")
            d = ns.cell(rowmap[r], c); d.value, d._style = v, st
    for r1, c1, r2, c2 in merges:
        ns.merge_cells(start_row=rowmap[r1], start_column=c1, end_row=rowmap[r1], end_column=c2)
    t = str(ns["A1"].value or "")
    today = datetime.date.today()
    nt = re.sub(r"\d{4}\.\d{1,2}\.\d{1,2}\s*조회", f"{today.year}.{today.month}.{today.day} 조회", t)
    ns["A1"] = nt
    tmp = out_path + ".tmp.xlsx"; nb.save(tmp); shutil.move(tmp, out_path)
    rep = [f"줄 수: 본보기 {len(old)} → 새 파일 {len(names)}"]
    if added: rep.append("새로 생긴 과목(위하고에 새로 나옴): " + ", ".join(added))
    if lost: rep.append("없어진 과목(본보기엔 있고 위하고엔 없음): " + ", ".join(lost))
    rep += [f"글자 바꿈: {x}" for x in texts] + [f"제목: {t} → {nt}"]
    return rep, rowmap


def recheck(tpl_path, out_path, grid, rowmap, old_m, new_m):
    """저장본 ↔ 위하고 값·본보기. 돌려줌: (문제 줄, 참고 줄)"""
    a = openpyxl.load_workbook(out_path).active
    b = openpyxl.load_workbook(tpl_path).active
    bad, note = [], []
    for i, g in enumerate(grid):
        r = 3 + i
        if a.cell(r, 1).value != g["nm_item"]: bad.append(f"{r}행 과목")
        for c, k in ((2, "p0"), (3, "p1"), (4, "p2")):
            if a.cell(r, c).value != (g.get(k) or 0): bad.append(f"{a.cell(r, c).coordinate} 값이 위하고와 다름")
    for r in range(3, b.max_row + 1):          # 본보기 E열~ 칸이 옮긴 자리에 있는지
        for c in range(5, b.max_column + 1):
            v = b.cell(r, c).value
            if v is None: continue
            w = a.cell(rowmap[r], c).value
            exp = remap_formula(v, rowmap) if isinstance(v, str) and v.startswith("=") else (
                v.replace(f"{old_m}월분", f"{new_m}월분") if isinstance(v, str) else v)
            if w != exp: bad.append(f"{b.cell(r, c).coordinate} → {a.cell(rowmap[r], c).coordinate} 계산식·메모가 다름")
    for r in range(3, b.max_row + 1):          # 누계가 줄어든 과목(결산금액·결산정리사항)
        if r in rowmap:
            for c in (3, 4):
                ov, nv = b.cell(r, c).value or 0, a.cell(rowmap[r], c).value or 0
                if isinstance(ov, (int, float)) and abs(nv) < abs(ov):
                    note.append(f"누계가 줄어듦(확인필요): {str(b.cell(r,1).value).strip()} {b.cell(2,c).value} {dig(nv-ov)}")
    # 계산식이 손익 큰 줄(매출~영업외비용)을 빠뜨렸는지: 금액 있는 큰 줄과 그 아래 줄이 어느 수식에도 안 나오면 알림
    refs = set()
    for row in a.iter_rows(min_row=3):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                refs |= {int(m.group(4)) for m in REF.finditer(c.value)}
    heads = [i for i, g in enumerate(grid) if re.match(r"\s*\d+\.\s", g["nm_item"])]   # 큰 줄 경계(1.~9.)
    for j, i in enumerate(heads):
        end = heads[j + 1] if j + 1 < len(heads) else len(grid)
        block = range(3 + i, 3 + end)
        if re.match(r"\s*[1-7]\.\s", grid[i]["nm_item"]) and (grid[i].get("p2") or 0) and not any(r in refs for r in block):
            note.append(f"계산식에 안 들어간 큰 줄(확인필요): {grid[i]['nm_item'].strip()} — 금액 {dig(grid[i]['p2'])}")
    return bad, note


def excel_errors(path):
    """엑셀로 열어 다시 계산한 뒤 수식 칸 중 오류(#REF! 등) 주소. 엑셀 COM, 파일은 읽기 전용."""
    ps = ("$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"try{{$w=$x.Workbooks.Open('{path}',0,$true);$x.CalculateFull();$o=@();"
          "foreach($s in $w.Worksheets){foreach($c in $s.UsedRange.Cells){if($c.HasFormula -and $c.Text -like '#*'){$o+=$s.Name+'!'+$c.Address(0,0)}}};"
          "$w.Close($false);'ERR:'+($o -join ',')}finally{$x.Quit()}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=120)
    m = re.search(r"ERR:(.*)", r.stdout)
    if not m: raise Stop(f"엑셀 재계산 검사 실패: {r.stderr.strip()[:200]}")
    return [x for x in m.group(1).strip().split(",") if x]


# ---------------- 위하고 ----------------
def wehago_read(ctx, biz, n, year):
    """결산자료입력 1~n월 그리드 줄 + 매입매출장 응답 줄."""
    import wehago_card_cash_match_axtax as wc
    mains = [pg for pg in ctx.pages if pg.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1: raise Stop(f"위하고 메인 탭 {len(mains)}개 (위하고 로그인 필요할 수 있음)")
    main = mains[0]
    if main.locator("input[type=password]").count(): raise Stop("위하고 로그인 화면 — 사람이 로그인")
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    if btn.count() != 1: raise Stop(f"위하고 검색 결과 '회계' 버튼 {btn.count()}개")
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if sa.locator("input[type=password]").count(): raise Stop("SmartA 로그인 화면")
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        sa.locator("a#menu_5").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SACL0101.text_link").first.click(); sa.wait_for_timeout(5000)
        dlg = lambda: sa.evaluate("()=>[...document.querySelectorAll('.dialog_data')].filter(e=>e.offsetWidth).length")
        def close_x():   # 처음 열 때 늦게 뜨는 매출원가 창 — X 로 닫음(저장 안 함). 안 닫으면 조회 버튼이 가려짐
            for _ in range(8):
                if dlg():
                    b = sa.locator(".dialog_data button.WSC_LUXButton:visible").first.bounding_box()
                    sa.mouse.click(b["x"] + b["width"] / 2, b["y"] + b["height"] / 2)
                sa.wait_for_timeout(1000)
            if dlg(): raise Stop("매출원가 창이 안 닫힘")
        close_x()
        mon = [i for i in sa.locator("input:visible").all() if re.fullmatch(r"\d\d", i.input_value() or "")]
        if len(mon) != 2: raise Stop(f"결산자료입력 기간 월 칸 {len(mon)}개")
        mon[1].click(); sa.keyboard.press("Control+A"); sa.keyboard.type(f"{n:02d}"); sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
        if mon[1].input_value() != f"{n:02d}" or mon[0].input_value() != "01": raise Stop("결산자료입력 기간 칸 확인 실패")
        close_x()
        cfg = []
        sa.on("response", lambda r: cfg.append(r) if "common/wongacfg" in r.url and r.request.method == "GET" else None)
        sa.locator("button:visible", has_text="조회").first.click(); sa.wait_for_timeout(3000)
        want = f"dm_sabegin={year}01&dm_saend={year}{n:02d}"
        if dlg():
            if not cfg or any(r.json() != [] for r in cfg):
                raise Stop("'매출원가코드 및 계정과목' 창에 설정이 있음 — 사람이 확인(빈 창일 때만 자동 확인)")
            b = sa.locator(".dialog_data button.SAOverConfirm:visible", has_text="확인").first.bounding_box()
            with sa.expect_response(lambda r: "/smarta/sacl0101/?" in r.url and want in r.url, timeout=30000) as ri:
                sa.mouse.click(b["x"] + b["width"] / 2, b["y"] + b["height"] / 2)
            if ri.value.status != 200: raise Stop("결산자료입력 응답 오류")
            sa.wait_for_timeout(1500)
        rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
        if len(rows) < 10 or not any("매출액" in r["nm_item"] for r in rows): raise Stop(f"결산자료입력 줄이 이상함({len(rows)}줄)")
        grid = [{k: r.get(k) for k in ("nm_item", "p0", "p1", "p2")} for r in rows]
    finally:
        sa.close()
    say(f"위하고 결산자료입력 1~{n}월 {len(grid)}줄 읽음")
    time.sleep(2)
    lines, _post = wc.query_wehago(ctx, main, biz)
    wc.verify_wehago(lines)
    say(f"위하고 매입매출장 {sum(1 for x in lines if x.get('ty_col') is None)}줄 읽음(월계 대조 통과)")
    return grid, lines


# ---------------- 홈택스 ----------------
class InvScreen:
    title = "전자(세금)계산서 합계표조회"; menu_item_id = INV_MENU; arrival_heading = "합계표"


def ht_query(h, clsf, gubun, per, year, dialogs, tail):
    label, m1, m2, q = per
    def radio(rid, wait):
        el = h.locator(P + rid)
        if not el.is_checked():
            h.evaluate("id => document.getElementById(id).click()", P[1:] + rid); h.wait_for_timeout(wait)
            if not el.is_checked(): raise Stop(f"홈택스 선택이 안 됨: {rid}")
    radio(CLSF[clsf], 6000)                        # 분류를 바꾸면 화면이 통째로 다시 그려짐
    radio(GUBUN[gubun], 2500)
    radio("radio5_input_2" if q else "radio5_input_1", 2500)   # 분기별 / 월별
    h.select_option(P + "selectbox6", str(year))
    if q: h.select_option(P + "selectbox8", q)
    else: h.select_option(P + "selectbox7", f"{m1:02d}월")
    h.wait_for_timeout(500)
    n0 = len(dialogs)
    with h.expect_response(lambda r: r.request.method == "POST" and r.request.resource_type in ("xhr", "fetch"), timeout=20000):
        h.evaluate("id => document.getElementById(id).click()", P[1:] + "trigger23")   # ★표 칸을 JS 로 비우지 말 것(다시 안 채움)
    js = """() => { const t=[...document.querySelectorAll('#mf_txppWframe table')].find(t=>(t.offsetWidth||t.offsetHeight)&&/총합계/.test(t.textContent));
      return t ? [...t.querySelectorAll('tr')].map(r=>[...r.children].map(c=>c.innerText.trim())) : null }"""
    for _ in range(30):
        h.wait_for_timeout(500)
        if len(dialogs) > n0: raise Stop(f"홈택스 메시지: {dialogs[-1]}")
        rows = h.evaluate(js)
        if rows and all(c != "" for r in rows[1:] for c in r): break
    else: raise Stop(f"홈택스 {clsf} {gubun} {label}: 합계표 빈칸")
    body = h.locator("#mf_txppWframe").inner_text()
    title = h.locator(P + "textbox922").inner_text().replace(" ", "")
    if clsf.replace("전자", "") not in title or f"({gubun})" not in title: raise Stop(f"홈택스 제목이 조건과 다름: {title}")
    last = calendar.monthrange(year, m2)[1]
    if f"{year}-{m1:02d}-01" not in body or f"{year}-{m2:02d}-{last:02d}" not in body: raise Stop(f"홈택스 거래기간이 {label} 이 아님")
    m = re.search(r"현재 조회되는 사업자는\s*([\d-]+)", body)
    if not m or not m.group(1).replace("-", "").endswith(tail): raise Stop("홈택스 조회 중인 사업자가 다름")
    head, tot = rows[0], next(r for r in rows if r[0] == "합계")
    return {k: int(v.replace(",", "")) for k, v in zip(head[1:], tot[1:])}


def hometax_read(biz, name, n, year, wh_period, store):
    """합계표(묶음, 다르면 월별로 다시) + 카드·현금. store=같은 날 결과 json 경로(이어하기)."""
    import hometax_axtax as ha
    from playwright.sync_api import sync_playwright
    res = json.load(open(store, encoding="utf-8")) if os.path.exists(store) else {}
    def save(): json.dump(res, open(store, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    todo = [(c, g, per) for c in CLSF for g in GUBUN for per in plan(n)]
    def run(items):
        ha.navigate_to_screen(InvScreen(), time.time() + 180, notify_every=60)
        with sync_playwright() as p:
            b = ha.connect_chrome(p); _, pg = ha.find_hometax_page(b)
            ha.switch_client(pg.main_frame, biz)
            dialogs = []
            pg.on("dialog", lambda d: (dialogs.append(d.message), d.accept()))
            for c, g, per in items:
                key = f"{c}|{g}|{per[1]:02d}-{per[2]:02d}"
                if key in res: continue
                res[key] = ht_query(pg, c, g, per, year, dialogs, biz[-4:]); save()
                say(f"홈택스 {c} {g} {per[0]}: {res[key]['매수']}매, 공급가액 {size(res[key]['공급가액'])}")
                time.sleep(random.uniform(2, 4))
    run(todo)
    # 위하고와 다른 묶음은 월별로 다시
    redo = []
    for c, g, per in todo:
        if per[1] != per[2]:
            k = f"{c}|{g}|{per[1]:02d}-{per[2]:02d}"
            if res[k]["공급가액"] != sum(wh_period(c, g, m, m) for m in range(per[1], per[2] + 1)):
                redo += [(c, g, (f"{m}월", m, m, None)) for m in range(per[1], per[2] + 1)]
    if redo:
        say(f"위하고와 다른 묶음 → 월별로 다시 {len(redo)}번"); run(redo)
    # 카드(상·하반기)·현금영수증(전체) — 기존 명령, 결과 폴더가 있으면 다시 안 함
    cmds = [("card", "카드상", ["card-sum", "--from-q", "1분기", "--to-q", "2분기"])]
    if n > 6: cmds.append(("card", "카드하", ["card-sum", "--from-q", "3분기", "--to-q", "4분기"]))
    cmds.append(("cash", "현금", ["cash-sum", "--quarter", "전체"]))
    for scr, sub, args in cmds:
        out = os.path.join(HT_OUT, datetime.date.today().strftime("%Y%m%d"), sub)
        if os.path.exists(os.path.join(out, name)): continue
        ha.navigate_to_screen({"card": ha.CardScreen, "cash": ha.CashScreen}[scr](), time.time() + 180, notify_every=60)
        r = subprocess.run([sys.executable, "-I", os.path.join(HERE, "hometax_axtax.py")] + args +
                           ["--biz-no", biz, "--name", name, "--year", str(year), "--out", out],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900)
        if "성공 1곳" not in r.stdout: raise Stop(f"홈택스 {sub} 조회 실패: {r.stdout.strip()[-200:]}")
        say(f"홈택스 {sub} 조회 끝"); time.sleep(3)
    return res


def card_cash(name, n, year):
    """홈택스 카드·판매대행·현금영수증 월별(공급대가). {'card': {m: v}, 'cash': {m: v}}"""
    import wehago_card_cash_match_axtax as wc, tempfile
    day = os.path.join(HT_OUT, datetime.date.today().strftime("%Y%m%d"))
    out = {"card": collections.defaultdict(int), "cash": collections.defaultdict(int)}
    with tempfile.TemporaryDirectory() as tmp:
        for sub in ("카드상", "카드하", "현금"):
            f = os.path.join(day, sub, name)
            if not os.path.exists(f): continue
            got, _ = wc.read_hometax(f, tmp)
            for k, src in (("card", "card"), ("card", "pg"), ("cash", "cash")):
                if sub.startswith("카드") != (k == "card") or not got.get(src): continue
                for ym, v in got[src].items():
                    if ym.startswith(str(year)) and int(ym[5:]) <= n: out[k][int(ym[5:])] += v
    return out


# ---------------- 대조 시트 ----------------
def compare(grid, lines, ht, cc, n, year):
    """돌려줌: (시트 줄들, 보고 줄들, 노란 줄 번호들)"""
    import wehago_card_cash_match_axtax as wc
    det = [x for x in lines if x.get("ty_col") is None and (wc.month_of(x.get("dm_gubun")) or "").startswith(str(year))
           and int(wc.month_of(x["dm_gubun"])[5:]) <= n]
    mo = lambda x: int(wc.month_of(x["dm_gubun"])[5:])
    def wp(c, g, m1, m2):
        t = 1 if g == "매출" else 2
        return sum(round(x["mn_mnam"] or 0) for x in det if x["ty_mth"] == t and x["ty_mth2"] in TYPES[(c, g)] and m1 <= mo(x) <= m2)
    rows, rep, yellow = [], [], []
    rows.append(["기간", "항목", "홈택스 매수", "홈택스 공급가액", "위하고 매입매출장(유형)", "차이(홈택스-위하고)"])
    for key, v in sorted(ht.items(), key=lambda kv: (kv[0].split("|")[0], kv[0].split("|")[1], kv[0].split("|")[2])):
        c, g, mm = key.split("|"); m1, m2 = map(int, mm.split("-"))
        w = wp(c, g, m1, m2); d = v["공급가액"] - w
        rows.append([f"{m1}~{m2}월" if m1 != m2 else f"{m1}월", f"{c} {g} ({','.join(map(str, sorted(TYPES[(c, g)])))})", v["매수"], v["공급가액"], w, d])
        if d: yellow.append(len(rows)); rep.append(f"다름: {c} {g} {m1}~{m2}월 {dig(d)}")
    for k, types, lab in (("card", CARD_T, "카드·판매대행 매출(공급대가, 17·18·19)"), ("cash", CASH_T, "현금영수증 매출(공급대가, 22·23·24)")):
        h = sum(cc[k].values()); w = sum(round(x["mn_sum"] or 0) for x in det if x["ty_mth"] == 1 and x["ty_mth2"] in types)
        rows.append([f"1~{n}월", lab, None, h, w, h - w])
        if h - w: yellow.append(len(rows)); rep.append(f"다름: {lab} {dig(h - w)}")
    # 결산자료입력 ↔ 매입매출장
    g = {x["nm_item"].strip(): x for x in grid}
    sales = next((x.get("p2") for x in grid if re.match(r"\s*1\.\s*매출액", x["nm_item"])), 0) or 0
    w_sales = sum(round(x["mn_mnam"] or 0) for x in det if x["ty_mth"] == 1)
    buy = (g.get("(2). 당기 상품 매입액") or {}).get("p1") or 0
    w_goods = sum(round(x["mn_mnam"] or 0) for x in det if x["ty_mth"] == 2 and x.get("nm_acctit") == "상품")
    rows += [[], ["결산자료입력 ↔ 위하고 매입매출장", "", "", "결산자료입력", "매입매출장", "차이(결산-매입매출장)"]]
    rows.append([f"1~{n}월", "매출액 ↔ 매출 전표 전체 공급가액", None, sales, w_sales, sales - w_sales])
    if sales - w_sales: yellow.append(len(rows)); rep.append(f"결산 매출액 ↔ 매출 전표 {dig(sales - w_sales)} (일반전표 매출 짐작)")
    rows.append([f"1~{n}월", "당기 상품 매입액 ↔ 매입 전표 중 계정 '상품'", None, buy, w_goods, buy - w_goods])
    if buy - w_goods: yellow.append(len(rows)); rep.append(f"결산 상품매입 ↔ 매입 전표(상품) {dig(buy - w_goods)} (일반전표 짐작)")
    # 매입 전표 중 상품 아닌 계정 (계산서·세금계산서 매입 — 홈택스 매입 합과 결산 상품매입이 다른 까닭)
    acc = collections.defaultdict(lambda: [0, 0, set()])
    for x in det:
        if x["ty_mth"] == 2 and x["ty_mth2"] in TYPES[("전자계산서", "매입")] | TYPES[("전자세금계산서", "매입")] and x.get("nm_acctit") != "상품":
            a = acc[(x["ty_mth2"], x.get("nm_acctit"), x.get("nm_trade"))]; a[0] += 1; a[1] += round(x["mn_mnam"] or 0); a[2].add(mo(x))
    rows += [[], ["매입 전표 중 계정이 '상품'이 아닌 것 (홈택스 매입 ↔ 결산 상품매입 차이 설명)", "", "", "건수", "공급가액", "달"]]
    for (t, an, tr), (cn, s, ms) in sorted(acc.items(), key=lambda kv: (kv[0][0], str(kv[0][1]))):
        rows.append(["", f"{t} {an} / {tr}", None, cn, s, ",".join(map(str, sorted(ms)))])
        rep.append(f"상품 아닌 계정: 유형 {t} {an} ({tr}) {cn}건 {size(s)}")
    other = collections.Counter(x["ty_mth2"] for x in det if not any(x["ty_mth2"] in v for v in TYPES.values()) and x["ty_mth2"] not in CARD_T | CASH_T)
    if other: rep.append("홈택스 합계표와 안 맞춘 위하고 유형(참고): " + ", ".join(f"{k} {v}줄" for k, v in other.items()))
    return rows, rep, yellow, wp


def write_sheet(path, rows, yellow, title):
    wb = openpyxl.load_workbook(path)
    if "홈택스대조" in wb.sheetnames: del wb["홈택스대조"]
    ws = wb.create_sheet("홈택스대조")
    ws.append([title]); ws["A1"].font = BOLD
    for r in rows: ws.append(r)
    for i in yellow:
        for c in ws[i + 1]: c.fill = YELLOW
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, int): c.number_format = "#,##0"
    for L, w in zip("ABCDEF", (14, 52, 12, 18, 22, 18)): ws.column_dimensions[L].width = w
    tmp = path + ".tmp.xlsx"; wb.save(tmp); shutil.move(tmp, path)
    b = openpyxl.load_workbook(path)["홈택스대조"]
    got = [[c.value for c in r] for r in b.iter_rows(min_row=2, max_row=len(rows) + 1)]
    want = [[None if v == "" else v for v in r] + [None] * (len(got[i]) - len(r)) for i, r in enumerate(rows)]   # 엑셀은 "" 을 빈칸으로 저장
    return got == want


# ---------------- 실행 ----------------
def find_biz(firm):
    ws = openpyxl.load_workbook(LIST, read_only=True).active
    hit = [r for r in ws.iter_rows(values_only=True) if r[2] and firm in str(r[2])]
    if len(hit) != 1: raise Stop(f"명단에서 '{firm}' 이 {len(hit)}곳 — 정확히 1곳이어야 함")
    b = re.sub(r"\D", "", str(hit[0][3]))
    if len(b) != 10: raise Stop("사업자번호 10자리 아님")
    return b


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template", nargs="?"); ap.add_argument("--month", type=int); ap.add_argument("--firm")
    ap.add_argument("--year", type=int); ap.add_argument("--skip-hometax", action="store_true"); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest: return selftest()
    tpl = os.path.abspath(a.template)
    base = os.path.basename(tpl)
    mm = re.search(r"(\d{1,2})월\s*귀속", base)
    if not mm: raise Stop("파일 이름에서 'N월 귀속' 을 못 찾음")
    old_m = int(mm.group(1))
    today = datetime.date.today()
    n = a.month or (today.month - 1 or 12)
    year = a.year or (today.year if today.month > 1 else today.year - 1)
    firm = a.firm or base.split()[0]
    biz = find_biz(firm)
    day = today.strftime("%Y%m%d")
    out = os.path.join(DESKTOP, f"{firm} {n}월 귀속 결산자료입력_{day}.xlsx")   # 결과는 바탕화면 (사용자 지정 2026-12-07)
    if os.path.exists(out): out = out[:-5] + f"_{datetime.datetime.now():%H%M}.xlsx"
    logdir = os.path.join(LOG_ROOT, day); os.makedirs(logdir, exist_ok=True)
    say(f"결산자료 확인: {firm}(****{biz[-4:]}) 본보기 {old_m}월 → {year}년 1~{n}월")
    from playwright.sync_api import sync_playwright
    wfile = os.path.join(logdir, f"{firm}_위하고_{n}월.json")
    if os.path.exists(wfile):
        d = json.load(open(wfile, encoding="utf-8")); grid, lines = d["grid"], d["lines"]; say("위하고: 오늘 읽은 값 다시 씀(지우면 새로 읽음)")
    else:
        with sync_playwright() as p:
            ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
            grid, lines = wehago_read(ctx, biz, n, year)
        json.dump({"grid": grid, "lines": lines}, open(wfile, "w", encoding="utf-8"), ensure_ascii=False)
    rep, rowmap = build(tpl, grid, old_m, n, out)
    bad, note = recheck(tpl, out, grid, rowmap, old_m, n)
    errs = excel_errors(out)
    say("새 파일 저장:", out)
    ht, cc = {}, {"card": {}, "cash": {}}
    _, _, _, wp = compare(grid, lines, {}, cc, n, year)
    if not a.skip_hometax:
        ht = hometax_read(biz, firm, n, year, wp, os.path.join(logdir, f"{firm}_홈택스_{n}월.json"))
        cc = card_cash(firm, n, year)
    rows, rep2, yellow, _ = compare(grid, lines, ht, cc, n, year)
    ok = write_sheet(out, rows, yellow, f"{firm} 홈택스·위하고 대조 ({year}.1~{n}월, {today:%Y.%m.%d} 조회)"
                     + ("" if ht else " — 홈택스 조회 안 함(--skip-hometax)"))
    if not ok: bad.append("홈택스대조 시트 저장본이 만든 값과 다름")
    bad2, _ = recheck(tpl, out, grid, rowmap, old_m, n)   # 시트 넣은 뒤에도 Sheet1 그대로인지
    bad += [x for x in bad2 if x not in bad]
    lines_out = ["[본보기 ↔ 새 파일]"] + rep + ["[재검사 문제]"] + (bad or ["없음(통과)"]) + \
        ["[엑셀 재계산 오류]"] + (errs or ["없음"]) + ["[확인필요]"] + (note or ["없음"]) + ["[홈택스·결산 대조]"] + (rep2 or ["모두 같음"])
    open(os.path.join(logdir, f"{firm}_결과_{n}월.txt"), "w", encoding="utf-8").write("\n".join(lines_out))
    print("\n".join(lines_out))
    say("끝. 결과 기록:", os.path.join(logdir, f"{firm}_결과_{n}월.txt"))
    if bad or errs:
        bad_name = out[:-5] + "_오류확인필요.xlsx"; shutil.move(out, bad_name); say("재검사 실패 → 이름 바꿈:", bad_name)
        sys.exit(1)


def selftest():
    assert plan(11) == [("1~6월", 1, 6, "1기 (예정+확정)"), ("7~9월", 7, 9, "2기 예정"), ("10월", 10, 10, None), ("11월", 11, 11, None)]
    assert plan(12)[-1] == ("7~12월", 7, 12, "2기 (예정+확정)") and len(plan(12)) == 2
    assert plan(4) == [("1~3월", 1, 3, "1기 예정"), ("4월", 4, 4, None)] and len(plan(2)) == 2
    assert size(0) == "0" and size(12345) == "5자리" and dig(0) == "같음"
    assert nth_keys(["a", "b", "a"]) == [("a", 1), ("b", 1), ("a", 2)]
    assert remap_formula("=SUM(E28+D30-D35)", {28: 30, 30: 32, 35: 37}) == "=SUM(E30+D32-D37)"
    assert remap_formula("=SUM($D$5/E5)", {5: 6}) == "=SUM($D$6/E6)"
    try: remap_formula("=D9", {}); raise AssertionError
    except Stop: pass
    # 8월 본보기(줄 적음) → 10월 위하고 줄(줄 많음)로 만들면 10월 파일과 같은 수식이 나와야 함 (사람이 만든 10월 파일로 검사)
    d = r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인\2026년 법인자료\경상농산"
    t8, t10 = os.path.join(d, "경상농산 8월 귀속  결산자료입력_20260904.xlsx"), os.path.join(d, "경상농산 10월 귀속 결산자료입력_20261104.xlsx")
    if os.path.exists(t8) and os.path.exists(t10):
        w10 = openpyxl.load_workbook(t10).active
        grid = [{"nm_item": w10.cell(r, 1).value, "p0": w10.cell(r, 2).value, "p1": w10.cell(r, 3).value, "p2": w10.cell(r, 4).value} for r in range(3, w10.max_row + 1)]
        import tempfile
        with tempfile.TemporaryDirectory() as tmp:
            o = os.path.join(tmp, "o.xlsx"); build(t8, grid, 8, 10, o)
            a = openpyxl.load_workbook(o).active
            diff = [c.coordinate for row in w10.iter_rows(min_row=3) for c in row if c.column >= 5 and a[c.coordinate].value != c.value]
            print("8월 본보기→10월 줄 수식 비교, 사람이 만든 10월과 다른 칸:", diff or "없음")
            # J5 = 사람이 글자를 바꿈, E38 = 사람이 '7. 영업외 비용'(10월에 새로 생김)을 식에 넣음 → 스크립트는 확인필요로 알려야 함
            assert diff == ["J5", "E38"], diff
            _, note = recheck(t8, o, grid, build(t8, grid, 8, 10, o)[1], 8, 10)
            assert any("영업외 비용" in x for x in note), note
    print("selftest 통과")


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        say(f"[멈춤] {e}"); sys.exit(2)
