# 한국대학봉사회 일반전표 1년치 중 보증금 계정 줄을 파일로(읽기만) — 퇴거·입주 정리 2026-12-08
import sys, json, collections, datetime
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한국대학봉사회"
OUTF = r"C:\hometax-axtax\debug_explore\채권채무코드\일반전표_보증금_한국대학봉사회_2026.json"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0101", f"{datetime.date.today():%m%d}")
    print("일반전표", len(rows))
    print("보증금 계정", collections.Counter((r.get("cd_acctit"), r.get("nm_acctit")) for r in rows if "보증금" in str(r.get("nm_acctit") or "")))
    keep = [r for r in rows if "보증금" in str(r.get("nm_acctit") or "") or str(r.get("cd_acctit", "")).startswith("120")]   # 미수금 전부 — 보증금을 미수금으로 넣은 줄도 있음(사용자)
    json.dump(keep, open(OUTF, "w", encoding="utf-8"), ensure_ascii=False)
    print("저장", len(keep))
