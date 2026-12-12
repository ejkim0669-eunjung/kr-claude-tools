# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 급여자료입력 1~9월(지급일은 회계전표처리 json) 구분2 내려받기 → 달마다 80900 과 김동민 지급액계 비교."""
import sys, os, json
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
from dohwa_payroll_check_axtax import nav, download_run, read_down
sys.stdout.reconfigure(encoding="utf-8")
sw = json.load(open(os.path.join(HERE, "swsa0106_근로.json"), encoding="utf-8"))
gl = json.load(open(os.path.join(HERE, "sabk0113.json"), encoding="utf-8"))[0]["json"]; gl = gl.get("resultData", gl)["data"]
amt = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
out = {}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [x for x in c.pages if "humanresource" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
    assert len(tabs) == 1, len(tabs)
    sa = tabs[0]
    for r in sw["rows"][:9]:
        m, day = int(r["ym_rvrs"][4:]), int(r["dt_pay"][6:])
        assert r["dt_pay"][4:6] == r["ym_rvrs"][4:] and str(r.get("fg_pay")) == "2", r
        nav(sa, "SWSA0101")
        f, _ = download_run(sa, 2026, m, day, "2", HERE)
        dst = os.path.join(HERE, f"급여_{m}월{os.path.splitext(f)[1]}"); os.replace(f, dst)
        w = read_down(dst); out[m] = w
        v = [amt(x) for x in gl if x["cd_acctit"] == "80900" and x["da_date"] == r["dt_pay"]]
        k = w.get("김동민", {})
        cmp = {key: ("같음" if v and k.get(key) == v[0] else "다름") for key in ("지급액계", "차인지급액")}
        print(m, "월 | 연구개발비 받는 사람", [n for n, x in w.items() if x.get("연구개발비")], "| 809 vs 김동민", cmp)
json.dump(out, open(os.path.join(HERE, "급여_1_9.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
