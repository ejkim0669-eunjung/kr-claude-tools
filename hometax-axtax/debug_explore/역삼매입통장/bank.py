"""본점 통장(1.은행) 미추천 12/22 교육비 출금 1줄 → 거래처 한국세무사회(348)·상대계정 미지급비용(이전 교육비 이력, 12/21 현금영수증과 같은 금액) → 전송.
[--apply](★쓰기). 미지급비용 줄은 이전에도 부서 없음. 미전송 줄이 이 한 줄이 아니면 멈춤."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
KEY = "20261222-4314"; CODE = "0000000348"; SANG = "미지급비용"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    s = tab(c, "SAAC0107"); R = bank(s); L = [r for r in R if str(r["ty_jungstat"]) in ("1", "4", "5")]
    print([(r["da_sbook"], r["ty_jungstat"], r["cd_trade"], r["nm_sang_acctit"]) for r in L])
    if [f"{r['da_sbook']}-{r['sq_sbook']}" for r in L] != [KEY]: raise SystemExit("미전송 줄이 예상과 다름 — 멈춤")
    if "--apply" not in sys.argv: raise SystemExit("미리보기 끝")
    if L[0]["cd_trade"] != CODE: print("거래처", au.bank_cell(s, KEY, "cd_trade", "348"))
    if s.evaluate(au.ROW_VAL, [KEY, "nm_sang_acctit"]) != SANG: print("상대계정", au.bank_cell(s, KEY, "nm_sang_acctit", SANG))
    R = bank(s); r = next(r for r in R if f"{r['da_sbook']}-{r['sq_sbook']}" == KEY)
    now = (r["cd_trade"], r["nm_trade"], r["nm_sang_acctit"], str(r["ty_jungstat"])); print("재조회", now)
    if (now[0], now[2], now[3]) != (CODE, SANG, "1"): s.screenshot(path=os.path.join(H, "bank_stop.png")); raise SystemExit("값이 계획과 다름 — 안 보냄")
    print(au.send_bank_tab(s, 0, "가능", "1", set(), True)); save("bank", [x for x in bank(s) if x.get("da_sbook")])
