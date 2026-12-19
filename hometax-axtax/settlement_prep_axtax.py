# -*- coding: utf-8 -*-
"""법인 결산 준비 — 결산자료입력 + 원재료·부재료 2025 비교 + 세무조정 준비상황 + 사업장 요청자료, 회사마다(--firm). 읽기만(위하고에 쓰지 않음).
  python -I settlement_prep_axtax.py --firm 대진메탈 --month 11            # 보통
  ... --refresh   지난해(2025) 자료도 다시 읽기(결산자료입력·손익·제조원가·원장)
  ... --excel     위하고 안 읽고 엑셀만 다시
단계 = debug_explore\\결산준비\\ (read_grid·read_fa·read_api·ledger_mat·ledger_pl·make_form·mat_compare·make_adj_prep), 회사 설정 = 설정\\<상호>.json
(없으면 명단에서 사업자번호 찾아 기본 설정을 만듦 — 감가상각 규칙·2025 조정·요청 문구는 사람이 채움), 자료 = 자료\\<상호>\\.
★그 회사 회계 탭이 하나만 있거나 없어야 함(없으면 위하고 메인 검색 → '회계', 같은 번호 '사용안함' 카드 뺌, 끝나면 닫음). 기수 2026 아니면 멈춤.
★화면 옮기기 = 머리말 메뉴 검색 → 새 탭 → 제목 확인 → 이전 탭 닫음. hash·새로고침·기수 버튼 쓰지 않음(화면지도 57)."""
import sys, os, re, json, subprocess, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import axtax_common as cm
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
D = os.path.join(cm.WORK, "debug_explore", "결산준비")
ap = argparse.ArgumentParser()
ap.add_argument("--firm", required=True); ap.add_argument("--month", type=int, required=True, help="결산 끝 달(1~12)")
ap.add_argument("--prev", help="비교할 이전 결산자료입력 엑셀(시트 '이전 파일 비교')"); ap.add_argument("--refresh", action="store_true"); ap.add_argument("--excel", action="store_true")
a = ap.parse_args()
if not 1 <= a.month <= 12: raise SystemExit("--month 1~12")
FIRM, MM = a.firm, f"{a.month:02d}"
CONF = os.path.join(D, "설정", FIRM + ".json")
if not os.path.exists(CONF):   # 처음 하는 회사: 기본 설정
    import settlement_check_axtax as s
    json.dump({"name": FIRM, "full": FIRM, "biz": s.find_biz(FIRM), "outdir": "", "dep_fixed": {}, "move800_to_500": False,
               "car_exclude": ["지게차"], "adj2025": [], "notes": {}, "req_hint": {}, "req_extra": [], "extra_rows": []},
              open(CONF, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"[새 설정] {CONF} — 감가상각 규칙(dep_fixed·move800_to_500)·2025 조정(adj2025)·요청 문구는 사람이 채움")
C = json.load(open(CONF, encoding="utf-8")); NAME = C.get("name", FIRM)
DATA = os.path.join(D, "자료", FIRM); os.makedirs(DATA, exist_ok=True)
ENV = {**os.environ, "AX_FIRM": FIRM}
if a.prev:
    if not os.path.exists(a.prev): raise SystemExit(f"[멈춤] --prev 파일 없음: {a.prev}")
    ENV["AX_PREV"] = a.prev
hdr = lambda x: " ".join(x.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))
TITLE = {"SACL0101": "결산자료입력", "SAAS0107": "고정자산관리대장", "SACL0104": "합계잔액시산표", "SABK0107": "계정별원장",
         "SACL0106": "손익계산서", "SACL0107": "제조원가명세서"}

def step(*args, soft=False):   # 단계 스크립트 하나 — 실패하면 끝 줄 그대로 보이고 멈춤(soft 면 알리고 계속)
    r = subprocess.run([sys.executable, "-I", *args], cwd=D, capture_output=True, text=True, encoding="utf-8", env=ENV)
    out = (r.stdout + r.stderr).strip().splitlines()
    for line in out[-(25 if r.returncode else 4):]: print("   ", line)
    if r.returncode and soft: print(f"[건너뜀] {args[0]} {' '.join(args[1:])} 실패 — 이 자료 없이 계속"); return None
    if r.returncode: raise SystemExit(f"[멈춤] {args[0]} 실패 — 위 오류 확인")
    return out

def tabs(c): return [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and NAME in x.locator("body").inner_text()[:3000]]

def check(sa):
    if cm.is_login(sa): raise SystemExit("[멈춤] 로그인 화면 — 사람이 로그인")
    if "2026.01.01" not in hdr(sa): raise SystemExit(f"[멈춤] 기수가 2026 아님({hdr(sa)[:30]}) — 사람이 2026 기수로")
    return sa

def find_tab(c):   # 이 회사 회계 탭 하나. 없으면 메인 검색 → '회계'로 열고 True(끝나면 닫기)
    t = tabs(c)
    if len(t) > 1: raise SystemExit(f"[멈춤] {NAME} 회계 탭 {len(t)}개 — 하나만 두세요")
    if t: return check(t[0]), False
    main = cm.wehago_main(c)
    for b in main.locator("button.mainDialog2__close:visible").all(): b.click()
    box = main.get_by_placeholder(cm.SEARCH_PH); box.fill(C["biz"]); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    card = lambda i: btn.nth(i).evaluate("b=>{let e=b;for(let k=0;k<8&&e.innerText.length<60;k++)e=e.parentElement;return e.innerText}")
    keep = [i for i in range(btn.count()) if "사용안함" not in card(i)]
    if len(keep) != 1: raise SystemExit(f"[멈춤] '회계' 버튼 {len(keep)}개")
    with c.expect_page(timeout=20000) as np: btn.nth(keep[0]).click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    if NAME not in sa.locator("body").inner_text()[:3000]: sa.close(); raise SystemExit(f"[멈춤] 연 탭에 '{NAME}' 글자 없음 — 설정 name 확인")
    return check(sa), True

def alive(c, sa):   # 결산자료입력 읽은 뒤 탭이 빈 화면(세무법인 첫 주소)이 될 때가 있음(대진메탈 2026-12-18) → 닫고 다시 열기
    if sa.get_by_placeholder(re.compile("메뉴명을 입력")).count() and NAME in sa.locator("body").inner_text()[:3000]: return sa
    print("   [다시 열기] 탭이 빈 화면 — 닫고 회사 탭 새로 엶"); sa.close()
    return find_tab(c)[0]

def on(sa, menu): return menu in sa.url and TITLE[menu] in sa.locator("body").inner_text()[:600]

def go(c, sa, menu):   # 메뉴 검색 → 새 탭 → 제목 확인 → 이전 탭 닫음(회사 탭은 늘 하나)
    if on(sa, menu): return sa
    box = sa.get_by_placeholder(re.compile("메뉴명을 입력"))
    box.click(); box.fill(TITLE[menu]); sa.wait_for_timeout(1200)
    sug = sa.locator("a:visible,li:visible", has_text=re.compile(rf"^\s*{TITLE[menu]}\s*$"))
    if not sug.count(): raise SystemExit(f"[멈춤] 메뉴 검색에 '{TITLE[menu]}' 없음")
    with c.expect_page(timeout=20000) as np: sug.first.click()
    nw = np.value; nw.wait_for_load_state("domcontentloaded")
    for _ in range(15):
        nw.wait_for_timeout(1000)
        if on(nw, menu): break
    else: raise SystemExit(f"[멈춤] {TITLE[menu]} 새 탭이 안 뜸")
    nw.wait_for_timeout(1500)
    for b in nw.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    check(nw); sa.close()
    return nw

have = lambda f: os.path.exists(os.path.join(DATA, f))
def ok_led25():
    return have("ledger_mat_2025.json") and json.load(open(os.path.join(DATA, "ledger_mat_2025.json"), encoding="utf-8")).get("_m") == 12

t = cm.Laps(); grid = f"grid_확인_{MM}.json"
if not a.excel:
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        sa, opened = find_tab(c)
        try:
            print("① 결산자료입력"); sa = go(c, sa, "SACL0101"); step("read_grid.py", "2026", str(a.month), grid)
            if a.refresh or not have("grid_2025.json"):   # 2025 비교 시트용(없어도 됨)
                sa = go(c, alive(c, sa), "SACL0101"); step("read_grid.py", "2025", "12", "grid_2025.json", soft=True)
            sa = alive(c, sa); opened = True
            t.lap("결산자료입력")
            mfg = any(g["nm_item"].strip() == "(2). 일반감가상각비" for g in json.load(open(os.path.join(DATA, grid), encoding="utf-8")))
            print("② 고정자산관리대장"); sa = go(c, alive(c, sa), "SAAS0107"); step("read_fa.py"); t.lap("고정자산")
            print("③ 합계잔액시산표"); sa = go(c, alive(c, sa), "SACL0104"); step("read_api.py", "SACL0104", "tb_2026.json"); t.lap("시산표")
            if a.refresh or not have("pl_2025.json"):
                print("③-2 손익계산서(전기 = 2025)"); sa = go(c, alive(c, sa), "SACL0106"); step("read_api.py", "SACL0106", "pl_2025.json")
            if mfg and (a.refresh or not have("mfg_2025.json")):
                print("③-3 제조원가명세서(전기 = 2025)"); sa = go(c, alive(c, sa), "SACL0107"); step("read_api.py", "SACL0107", "mfg_2025.json")
            t.lap("2025 손익")
            print("④ 원장(원재료·부재료, 세무조정 손익 계정)"); sa = go(c, alive(c, sa), "SABK0107")
            step("ledger_mat.py", "2026", str(a.month), *(["2025", "12"] if a.refresh or not ok_led25() else []))
            step("ledger_pl.py"); t.lap("원장")
        finally:
            if opened: sa.close()   # 이 명령이 연 탭만 닫음
for f in (grid, "fa_2026.json", "tb_2026.json", "ledger_mat_2026.json", "ledger_mat_2025.json", "ledger_pl_2026.json", "pl_2025.json"):
    if not have(f): raise SystemExit(f"[멈춤] 자료\\{FIRM}\\{f} 없음 — --excel 없이 돌리기")
if json.load(open(os.path.join(DATA, "ledger_mat_2026.json"), encoding="utf-8")).get("_m") != a.month: raise SystemExit("[멈춤] 2026 원장 끝 달이 다름 — --excel 빼고 다시")
print("⑥ 결산자료입력 엑셀"); step("make_form.py", str(a.month), grid, soft=True)   # 위하고에 이미 감가상각이 들어가 있으면 멈추는 단계 — 요청자료는 계속
print("⑦ 원재료·부재료 2025 비교"); step("mat_compare.py", grid)
print("⑧ 세무조정 준비상황·사업장 요청자료"); step("make_adj_prep.py", str(a.month)); t.lap("엑셀")
print(t)
