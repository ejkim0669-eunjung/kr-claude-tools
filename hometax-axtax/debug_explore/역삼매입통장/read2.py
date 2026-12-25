"""read.py 가 열어 둔 본점 탭에서 7/1~ 다시 조회해 저장(읽기만). 본점은 회계기간 7/1~다음 해 6/30 이라 시작일 0101 이 2027.01.01 이 됨 → 0701.
인자: card cash bank (없으면 셋 다)"""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read import *
def tab(c, scr):
    T = [x for x in c.pages if scr in x.url and Y.tab_title_ok(x.title())]
    if len(T) != 1 or au.is_login(T[0]): raise SystemExit(f"{scr} 본점 탭 {len(T)}개")
    T[0].bring_to_front(); return T[0]
def cc(s):
    au.cc_prepare(s, "매입", "0701"); s.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); s.wait_for_timeout(500); return s.evaluate(ALL)
def bank(s):
    with s.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
        s.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
    s.wait_for_timeout(2000); au.bank_filter(s, "전체"); return s.evaluate(ALL)
if __name__ == "__main__":
  with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    for n in sys.argv[1:] or ["card", "cash", "bank"]:
        s = tab(c, {"card": "SAAC0105", "cash": "SAAC0106", "bank": "SAAC0107"}[n])
        R = bank(s) if n == "bank" else cc(s)
        s.screenshot(path=os.path.join(H, n + ".png")); save(n, [r for r in R if r.get("da_sbook")])
