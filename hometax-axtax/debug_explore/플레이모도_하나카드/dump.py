# 플레이모도클럽(본사) 2026 10~11월 일반전표·매입매출전표 줄을 json 으로(읽기만) — 2026-12-16 하나카드 명세서 대조용
import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
from wehago_payroll_check_axtax import LIST
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
W.FIRM = "플레이모도클럽"; L.YEAR = 2026
# 명단에 본사·정자지점 두 줄 — 본사(영문 상호가 붙은 줄)만
hits = [re.sub(r"\D", "", str(r[3] or "")) for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)
        if "플레이모도" in str(r[2] or "") and "지점" not in str(r[2] or "")]
assert len(hits) == 1 and len(hits[0]) == 10, f"본사 줄 {len(hits)}개"
W.biz_no = lambda: hits[0]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    for m0 in [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]:
        for b in m0.locator("button.mainDialog2__close:visible").all():   # 메인 광고 창
            b.click(); m0.wait_for_timeout(800)
    sa = W.open_slip(c); sa.bring_to_front()
    gl = W.show_period(sa, "1001", "1130")
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    sl = []
    for m in (10, 11):
        r, _ = L.query(sa, m); sl += r; sa.wait_for_timeout(2500)
json.dump({"gl": gl, "sl": sl}, open(os.path.join(HERE, "전표_10_11.json"), "w", encoding="utf-8"), ensure_ascii=False)
print("일반전표 줄", len(gl), "매입매출 줄", len(sl))
