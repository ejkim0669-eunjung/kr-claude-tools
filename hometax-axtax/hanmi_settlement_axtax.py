# -*- coding: utf-8 -*-
"""한미에프앤에프 결산 — 결산자료입력 + 원재료·부재료 2025 비교 + 세무조정 준비상황(사업장 요청자료) 한 번에. 읽기만(위하고에 쓰지 않음).
  python -I hanmi_settlement_axtax.py --month 11            # 보통: 2025 자료는 있던 json 다시 씀
  python -I hanmi_settlement_axtax.py --month 11 --refresh  # 2025 원장도 다시 읽기
  python -I hanmi_settlement_axtax.py --month 11 --ledger   # 손익 원장(과태료·경조사비, 약 4분)도 다시 읽기
  python -I hanmi_settlement_axtax.py --month 11 --excel    # 위하고 안 읽고 엑셀 세 개만 다시
단계 스크립트 = debug_explore\\한미에프앤에프결산\\ (read_grid·read_fa·read_tb·ledger_mat·ledger_pl·make_form·mat_compare·make_adj_prep).
★한미 회계 탭(2026 기수)이 하나만 열려 있어야 함. 그 탭의 화면을 메뉴 ID(hash)로 옮겨 가며 읽고, 끝나면 원래 화면으로 돌려놓음.
★기수 버튼은 누르지 않음(2026-12-18 사고: 홈 버튼이 사무소 회사로 가서 그 회사 기수가 바뀜). 2025 원장은 요청 본문만 바꿔 읽음."""
import sys, os, re, json, subprocess, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import axtax_common as cm
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
D = os.path.join(cm.WORK, "debug_explore", "한미에프앤에프결산")
FIRM = "한미에프앤에프"
ap = argparse.ArgumentParser()
ap.add_argument("--month", type=int, required=True, help="결산 끝 달(1~12)")
ap.add_argument("--refresh", action="store_true"); ap.add_argument("--ledger", action="store_true"); ap.add_argument("--excel", action="store_true")
a = ap.parse_args()
if not 1 <= a.month <= 12: raise SystemExit("--month 1~12")
MM = f"{a.month:02d}"
hdr = lambda x: " ".join(x.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))

def step(*args):   # 단계 스크립트 하나 — 실패하면 그 줄 그대로 보이고 멈춤
    r = subprocess.run([sys.executable, "-I", *args], cwd=D, capture_output=True, text=True, encoding="utf-8")
    out = (r.stdout + r.stderr).strip().splitlines()
    for line in out[-4:]: print("   ", line)
    if r.returncode: raise SystemExit(f"[멈춤] {args[0]} 실패 — 위 오류 확인")
    return out

BIZ = "3018613891"
TITLE = {"SACL0101": "결산자료입력", "SAAS0107": "고정자산관리대장", "SACL0104": "합계잔액시산표", "SABK0107": "계정별원장"}
def tabs(c): return [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and FIRM in x.locator("body").inner_text()[:3000]]

def check(sa):
    if cm.is_login(sa): raise SystemExit("[멈춤] 로그인 화면 — 사람이 로그인")
    if "2026.01.01" not in hdr(sa): raise SystemExit(f"[멈춤] 기수가 2026 아님({hdr(sa)[:30]}) — 사람이 16기로")
    return sa

def find_tab(c):   # 한미 회계 탭 하나. 없으면 위하고 메인 검색 → '회계'(같은 번호 '사용안함' 카드 뺌)로 열고 True(끝나면 닫기)
    t = tabs(c)
    if len(t) > 1: raise SystemExit(f"[멈춤] {FIRM} 회계 탭 {len(t)}개 — 하나만 두세요")
    if t: return check(t[0]), False
    main = cm.wehago_main(c)
    for b in main.locator("button.mainDialog2__close:visible").all(): b.click()
    box = main.get_by_placeholder(cm.SEARCH_PH); box.fill(BIZ); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    card = lambda i: btn.nth(i).evaluate("b=>{let e=b;for(let k=0;k<8&&e.innerText.length<60;k++)e=e.parentElement;return e.innerText}")
    keep = [i for i in range(btn.count()) if "사용안함" not in card(i) and FIRM in card(i)]
    if len(keep) != 1: raise SystemExit(f"[멈춤] '회계' 버튼 {len(keep)}개")
    with c.expect_page(timeout=20000) as np: btn.nth(keep[0]).click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    return check(sa), True

def on(sa, menu):   # 주소 + 화면 머리 제목 둘 다
    return menu in sa.url and TITLE[menu] in sa.locator("body").inner_text()[:600]

def go(c, sa, menu):
    """메뉴 검색칸에 화면 이름 → 새 탭으로 열림 → 제목 확인 → 이전 탭 닫음(한미 탭은 늘 하나).
    ★hash 바꾸기는 화면이 안 따라올 때가 있고, 새로고침하면 사무소 빈 화면이 됨(2026-12-18) — 둘 다 쓰지 않음."""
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

def ok25():   # 2025 원장 json 이 지금 형식(끝 달 12)인지
    f = os.path.join(D, "ledger_mat_2025.json")
    return os.path.exists(f) and json.load(open(f, encoding="utf-8")).get("15300", {}).get("m") == 12

t = cm.Laps(); grid = f"grid_확인_{MM}.json"
if not a.excel:
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        sa, opened = find_tab(c)
        try:
            print("① 결산자료입력 그리드"); sa = go(c, sa, "SACL0101"); step("read_grid.py", "확인", f"_{MM}", MM); t.lap("결산자료입력")
            print("② 고정자산관리대장"); sa = go(c, sa, "SAAS0107"); step("read_fa.py"); t.lap("고정자산")
            print("③ 합계잔액시산표"); sa = go(c, sa, "SACL0104"); step("read_tb.py"); t.lap("시산표")
            print("④ 원재료·부재료 원장"); sa = go(c, sa, "SABK0107")
            jobs = ["2026", str(a.month)] + (["2025", "12"] if a.refresh or not ok25() else [])
            step("ledger_mat.py", *jobs); t.lap("원장")
            if a.ledger:
                print("⑤ 손익 원장(과태료·경조사비)"); step("ledger_pl.py"); t.lap("손익원장")
        finally:
            if opened: sa.close()   # 이 명령이 연 탭은 닫음, 원래 있던 탭은 마지막 화면(원장)으로 남김
for f in (grid, "fa_2026.json", "tb_2026.json", "ledger_mat_2026.json", "ledger_mat_2025.json", "ledger_pl_2026.json", "grid_2025.json", "pl_2025.json", "mfg_2025.json"):
    if not os.path.exists(os.path.join(D, f)): raise SystemExit(f"[멈춤] {f} 없음 — --excel 없이 돌리거나 2025 자료 스크립트 먼저")
m26 = json.load(open(os.path.join(D, "ledger_mat_2026.json"), encoding="utf-8"))["15300"]["m"]
if m26 != a.month: raise SystemExit(f"[멈춤] 2026 원장이 {m26}월까지 — --excel 빼고 다시")
print("⑥ 결산자료입력 엑셀"); step("make_form.py", str(a.month), grid)
print("⑦ 원재료·부재료 2025 비교"); step("mat_compare.py", grid)
print("⑧ 세무조정 준비상황"); step("make_adj_prep.py", str(a.month)); t.lap("엑셀")
pl_day = datetime.date.fromtimestamp(os.path.getmtime(os.path.join(D, "ledger_pl_2026.json")))
print(f"[참고] 손익 원장 {pl_day} 읽음{' — 오래됨, --ledger 로 다시' if (datetime.date.today() - pl_day).days > 7 else ''}")
print(t)
