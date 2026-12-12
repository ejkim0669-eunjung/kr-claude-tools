# 사업소득자_미지급금_코드.json 의 todo 줄에 거래처 코드 넣기. ★쓰기. 줄이 딱 하나(날짜·전표·25300·빈 거래처·적요·금액)일 때만, 끝나고 재조회 대조.
# 사용: python -I saup_trade_apply.py [--max N]   (대리이체·플리 정산 적요는 사업소득 지급이 아니라 뺌 — 2026-12-10)
import sys, json, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
d = r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\\"
SKIP = re.compile(r"대리이체|플리")
mx = int(sys.argv[sys.argv.index("--max") + 1]) if "--max" in sys.argv else None
todo = [x for x in json.load(open(d + "사업소득자_미지급금_코드.json", encoding="utf-8"))["todo"] if not SKIP.search(str(x["remark"]))][:mx]
w.FIRM = "에이블투앤티포"
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
same = lambda g, x: g.get("da_date") == x["da_date"] and str(g.get("no_acct")) == x["no_acct"] and g.get("cd_acctit") == "25300" \
    and not str(g.get("cd_trade") or "").strip() and g.get("nm_remark") == x["remark"] and amt(g) == x["amt"]
print("넣을 줄", len(todo))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    G = w.show_period(sa, "0101", "1210")
    pos = []
    for x in todo:
        h = [i for i, g in enumerate(G) if same(g, x)]
        if len(h) != 1:
            sys.exit(f"{x['da_date']} {x['no_acct']} 맞는 줄 {len(h)}개 — 아무것도 안 쓰고 멈춤")
        pos.append(h[0])
    for x, i in zip(todo, pos):
        w.edit(sa, i, "cd_trade", "", x["code"])
    sa.wait_for_timeout(1500)
    G2 = w.show_period(sa, "0101", "1210")
    bad = [x for x, i in zip(todo, pos) if not (G2[i].get("da_date") == x["da_date"] and str(G2[i].get("no_acct")) == x["no_acct"]
                                                and str(G2[i].get("cd_trade") or "").strip() == x["code"] and amt(G2[i]) == x["amt"])]
    print(f"재조회: {len(todo) - len(bad)}줄 같음, 다름 {len(bad)}")
