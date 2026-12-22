# 아이러브안과 2026 세금과공과 안분 — 33800 인출금 줄 적요를 지방세 과세증명서 기준으로 (2026-12-20, 사용자 요청)
# python -I remark.py [--acct 81700] [--apply]   (fix.py 로 계정 고친 뒤. 증명서에 없는 9/29 #14·17·18 과 종부세(국세)는 손 안 댐)
import sys, os, re, argparse
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"
REMARK = {   # (일자, 전표) → 적요. 근거 = cert_2026.py(강남구)·cert_songdo.py(연수구)·cert_yangpyeong.py(양평군)
    ("20260731", 28): "양평 재산세(주택) 옥천면 용천리564-14",
    ("20260731", 29): "송도 재산세(건축물) C1818호",
    ("20260731", 30): "신사동609-4 재산세(건축물) 안과외(546.61/714.65)",
    ("20260731", 31): "신사동609-4 재산세(주택) 7월",
    ("20260831", 9): "주민세(개인분)",
    ("20260831", 10): "지방소득세(종합소득) 2025귀속 2차",
    ("20260929", 13): "송도 재산세(토지) C1818호",
    ("20260929", 15): "양평 재산세(토지) 옥천면 용천리316외",
    ("20260929", 16): "신사동609-4 재산세(토지) 안과외(546.61/887.69)",
    ("20260929", 19): "신사동609-4 재산세(주택) 9월",
}
REMARK_817 = {   # 세금과공과에 남은 지방세 줄(2026-12-20 사용자 요청). 2/9 자동차세 환급·연체금·건강보험 줄은 증명서에 없어 손 안 댐
    ("20260126", 2): "자동차세(자동차)·지방교육세 129거2210",
    ("20260126", 3): "자동차세(자동차)·지방교육세 36두3756",
    ("20260126", 4): "등록면허세(면허) 병원",
    ("20260126", 5): "자동차세(자동차)·지방교육세 129거2210 수시분",
    ("20260731", 30): "신사동609-4 재산세(건축물) 안과분(546.61/714.65)",
    ("20260831", 11): "주민세(사업소분)·지방교육세 안과",
    ("20260929", 16): "신사동609-4 재산세(토지) 안과분(546.61/887.69)",
}
ap = argparse.ArgumentParser(); ap.add_argument("--apply", action="store_true"); ap.add_argument("--acct", default="33800"); a = ap.parse_args()
if a.acct == "81700": REMARK = REMARK_817
grid = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")
    t = [x for x in c.pages if "/account/SABK0102" in x.url]   # 원장 탭(SABK0107)도 열려 있으면 open_slip 이 못 고름 → 일반전표 탭을 바로
    sa = t[0] if len(t) == 1 else W.open_slip(c); sa.bring_to_front()
    if W.FIRM not in head(sa) or "(급여)" in head(sa): raise W.Stop("일반전표 탭이 다른 회사")
    cur, n = None, 0
    for (d, no), rm in REMARK.items():
        g = W.show_period(sa, d[4:], d[4:]) if d != cur else grid(sa); cur = d
        k = [i for i, r in enumerate(g) if str(r.get("da_date")) == d and int(r.get("no_acct") or 0) == no
             and str(r["ty_gubn"]) == "3" and r["cd_acctit"] == a.acct]
        if len(k) != 1: raise W.Stop(f"{d}-{no} {a.acct} 줄 {len(k)}개")
        now = str(g[k[0]].get("nm_remark") or "").strip()
        if now == rm: print(f"{d}-{no} 이미 됨"); continue
        print(f"{d}-{no} 적요 '{now}' → '{rm}'", flush=True)
        if not a.apply: continue
        W.edit(sa, k[0], "nm_remark", now, rm)
        g = W.show_period(sa, d[4:], d[4:])
        got = [str(r.get("nm_remark") or "").strip() for r in g if str(r.get("da_date")) == d and int(r.get("no_acct") or 0) == no and r["cd_acctit"] == a.acct]
        print("  재조회", "같음" if got == [rm] else f"다름 {got}", flush=True)
        if got != [rm]: raise W.Stop("재조회 적요가 다름 — 멈춤")
        n += 1
print("끝 — 고친 적요", n)
