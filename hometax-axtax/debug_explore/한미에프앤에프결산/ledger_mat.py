# -*- coding: utf-8 -*-
"""읽기만: 한미에프앤에프 계정별원장(SABK0107) 원재료 153·부재료 162 → ledger_mat_YYYY.json.
인자: 해 끝달 [해 끝달 ...]  예) 2026 11 2025 12
★기수는 바꾸지 않는다(2026-12-18 기수 버튼 사고 → 사무소 회사 기수가 바뀜, 옛 방식 = ledger_mat_old_setyear.py.bak). 원장 요청(jungi_slip POST)
  본문의 기간·gisu·ym_insa 만 page.route 로 바꿔 보낸다. 같은 탭이 SABK0107 이어야 함(hanmi_settlement_axtax.py 가 옮김)."""
import sys, os, re, json, calendar
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
import axtax_common as cm
from playwright.sync_api import sync_playwright
ARGS = sys.argv[1:] or ["2026", "11", "2025", "12"]
JOBS = [(int(ARGS[i]), int(ARGS[i + 1])) for i in range(0, len(ARGS), 2)]
CODES = ("153", "162")

def body_for(b, y, m):
    cur = int(re.search(r"gisu=(\d+)", b).group(1)); cy = int(re.search(r"start_slip_date=(\d{4})", b).group(1))
    end = f"{y}{m:02d}{calendar.monthrange(y, m)[1]}"
    for k, v in (("start_slip_date", f"{y}0101"), ("end_slip_date", f"{y}1231"), ("from_search_date", f"{y}0101"),
                 ("to_search_date", end), ("gisu", str(cur - (cy - y))), ("ym_insa", str(y))):
        b, n = re.subn(rf"(?<![a-z_]){k}=[^&]*", f"{k}={v}", b)
        if n != 1: raise SystemExit(f"요청 본문에 {k} {n}개")
    return b

with sync_playwright() as p:
    real = p.chromium.connect_over_cdp(cm.CDP).contexts[0]
    tabs = [x for x in real.pages if "/account/SABK0107" in x.url and "한미에프" in x.locator("body").inner_text()[:3000]]
    if len(tabs) != 1: raise SystemExit(f"한미 원장 탭 {len(tabs)}개")
    sa = tabs[0]
    if cm.is_login(sa): raise SystemExit("로그인 화면 — 멈춤")
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(5000)
    for y, m in JOBS:
        want = {}
        sa.route(re.compile(r"sabk0107/jungi_slip"), lambda route: route.continue_(post_data=body_for(route.request.post_data, y, m)))
        try:
            for code in CODES:
                got = []; h = lambda r: got.append(r) if "jungi_slip" in r.url else None; sa.on("response", h)
                cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
                if not cell.count(): raise SystemExit(f"{code} 줄 못 찾음")
                cell.first.click(); sa.wait_for_timeout(3500); sa.remove_listener("response", h)
                if not got: raise SystemExit(f"{y} {code} 응답 없음")
                rows = got[-1].json()
                ac = {str(r.get("cd_acctit")) for r in rows if r.get("cd_acctit")}
                ds = sorted(r.get("da_date_all") or "" for r in rows if r.get("da_date") and r.get("da_date_all"))
                assert ac <= {code + "00"}, f"{code} 응답 계정 {ac}"
                assert not ds or (ds[0][:4] == ds[-1][:4] == str(y) and ds[-1][4:6] <= f"{m:02d}"), f"{y} {code} 날짜 {ds[:1]}~{ds[-1:]}"
                want[code + "00"] = {"y": y, "m": m, "rows": rows}
                print(y, f"1~{m}월", code, "줄", len(rows)); sa.wait_for_timeout(1200)
        finally:
            sa.unroute(re.compile(r"sabk0107/jungi_slip"))
        json.dump(want, open(os.path.join(HERE, f"ledger_mat_{y}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
