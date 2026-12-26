# -*- coding: utf-8 -*-
"""한미식품 [엣지] 장부 읽기 — ★조회만(전표 화면의 저장·삭제·추가 버튼은 코드에 없음, 2026-12-25).
사용: python -I read.py gl | sales | tb | pl | mfg | bs | fa | ledger K N   (한 번에 하나씩)
SmartA 는 메인 화면 검색칸을 쓰지 않고 window.open 으로 연다 — 다른 세션이 검색칸을 쓰는 중이어도 안 부딪힘.
ledger K N = 계정별원장(SABK0107), 시산표(tb.json) 계정을 N 조각으로 나눈 K 번째. 결과 json = 이 폴더."""
import sys, os, re, json, time
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm
from playwright.sync_api import sync_playwright
U = "https://smarta.wehago.com/#/smarta/account?wehagoT&cNum=10531299&taxNum=1080625&taxAccounts=29&taxDate=2026010120261231&yn_private=0"
PART = sys.argv[1] if __name__ == "__main__" else "ledger"
MENU = {"gl": "SABK0102", "sales": "SABK0116", "tb": "SACL0104", "bs": "SACL0105", "pl": "SACL0106", "mfg": "SACL0107", "fa": "SAAS0107", "ledger": "SABK0107"}[PART]


def save(n, o):
    json.dump(o, open(os.path.join(HERE, n), "w", encoding="utf-8"), ensure_ascii=False, default=str)


def main():
    t0 = time.time()
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
        m = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
        mine = lambda: [x for x in c.pages if "10531299" in x.url]      # expect_page 는 다른 세션이 연 탭을 잡을 수 있어 주소로 고른다
        if mine(): raise SystemExit("한미 엣지 탭이 이미 열려 있음 — 다른 작업일 수 있어 멈춤")
        m.evaluate("u=>{window.open(u)}", U)
        for _ in range(100):
            if mine(): break
            m.wait_for_timeout(200)
        sa, = mine()
        try:
            sa.bring_to_front(); sa.get_by_text("일반전표입력", exact=True).first.wait_for(timeout=30000); sa.wait_for_timeout(1500)
            assert "[엣지](주)한미식품" in sa.locator("body").inner_text()[:200], "다른 회사 탭"
            if PART == "ledger":   # 주소로 건너뛰면 '메뉴 권한' 안내가 뜰 때가 있음 → 정상 메뉴로 들어간다. 그래도 안내가 뜨면 멈춤
                sa.get_by_text(re.compile("^주요장부")).first.evaluate("e=>e.click()"); sa.wait_for_timeout(1500)
                sa.locator("a#SABK0107").first.evaluate("e=>e.click()"); sa.wait_for_timeout(5000)
                if "메뉴 권한" in sa.locator("body").inner_text(): raise SystemExit("계정별원장 메뉴 권한 없음 안내 — 멈춤")
            else:
                sa.get_by_text("일반전표입력", exact=True).first.click(); sa.wait_for_timeout(4000)
            if PART not in ("gl", "ledger"):
                sa.evaluate("(m)=>{location.hash=location.hash.replace(/[A-Z]{4}\\d{4}/,m)}", MENU); sa.wait_for_timeout(5000)
            assert MENU in sa.url, sa.url[:90]
            for b in ([] if PART == "ledger" else sa.locator("button[class*=commonDialog][class*=__close]:visible").all()):   # 원장 화면에서 이 X 를 누르면 조회 칸이 사라짐
                b.click(); sa.wait_for_timeout(300)
            q = sa.locator("button:visible", has_text="조회").last if PART == "ledger" else sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last
            if PART == "gl":
                import wehago_research_salary_axtax as W
                rows = [r for r in W.show_period(sa, "0101", "1231") if r.get("da_date")]
                save("gl.json", rows); print("일반전표", len(rows), rows[0]["da_date"], rows[-1]["da_date"])
            elif PART == "fa":
                q.click(); sa.wait_for_timeout(6000)
                rows = sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)")
                save("fa.json", rows); print("고정자산", len(rows), list(rows[0])[:60] if rows else "")
            elif PART == "sales":
                with sa.expect_response(lambda r: "/smarta/sabk0116/tab_search" in r.url, timeout=90000) as ri: q.click()
                rows = ri.value.json()["result"]; save("sales.json", rows); print("매입매출장", len(rows), ri.value.request.post_data[:300])
            elif PART == "ledger":
                # 원장 요청(jungi_slip) 본문의 계정만 바꿔 조회한다(계정 줄을 하나씩 누르는 것과 같은 조회).
                cur = []
                def body(b):
                    A, B, y = cur
                    for k, v in {"from_cd_acctit": A, "to_cd_acctit": B, **({} if y == "2026" else {"start_slip_date": f"{y}0101", "end_slip_date": f"{y}1231", "from_search_date": f"{y}0101",
                                 "to_search_date": f"{y}1231", "gisu": str(29 - 2026 + int(y)), "ym_insa": y})}.items():
                        b, n = re.subn(rf"(?<![a-z_]){k}=[^&]*", f"{k}={v}", b); assert n == 1, k
                    return b
                sa.route(re.compile("sabk0107/jungi_slip"), lambda r: r.continue_(post_data=body(r.request.post_data)))
                tb = [x for x in json.load(open(os.path.join(HERE, "tb.json"), encoding="utf-8")) if "/account/" in x["url"]][0]["body"]
                codes = [r["cd_acctit"] for r in tb.get("resultData", tb)["main_rows"] if r.get("gubun") == 3 and r["cd_acctit"] != "10100"]   # 현금은 일반전표로 충분
                k, n = int(sys.argv[2]), int(sys.argv[3]); f = os.path.join(HERE, f"ledger_{k}.json")
                out = json.load(open(f, encoding="utf-8")) if os.path.exists(f) else {}   # 끊기면 다시 실행 = 남은 계정만
                for code in codes[len(codes) * (k - 1) // n: len(codes) * k // n]:
                    if code in out: continue
                    cur[:] = [code, code, "2026"]
                    with sa.expect_response(lambda r: "sabk0107/jungi_slip" in r.url, timeout=60000) as ri: q.evaluate("b=>b.click()")
                    rows = ri.value.json()
                    if not {r["cd_acctit"] for r in rows if r.get("cd_acctit")} <= {code}: raise SystemExit(f"{code} 응답에 다른 계정")
                    out[code] = rows; save(f"ledger_{k}.json", out); print(code, len(rows), f"{time.time()-t0:.0f}초", flush=True); sa.wait_for_timeout(400)
                print("원장", len(out), "계정", sum(map(len, out.values())), "줄")
            else:
                log = []
                sa.on("response", lambda r: log.append(r) if f"smarta/{MENU.lower()}" in r.url and r.request.method == "GET" and r.status == 200 else None)
                q.click(); sa.wait_for_timeout(9000)
                save(PART + ".json", [{"url": r.url, "body": r.json()} for r in log]); print(PART, "응답", len(log), [re.sub(r"[?].*", "", r.url)[-40:] for r in log])
        finally:
            sa.close()
    print(f"[시간] {time.time()-t0:.0f}초")


if __name__ == "__main__":
    main()
