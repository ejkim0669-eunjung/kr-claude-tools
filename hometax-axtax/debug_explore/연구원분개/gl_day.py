# -*- coding: utf-8 -*-
"""일반전표입력(SABK0102) '기간' 조회로 하루치 전표만 띄우고 그리드 줄 저장 (읽기만).
사용: python -I gl_day.py 1125   → gl_day_1125.json, gl_day_1125.png"""
import sys, os, json, re
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.stdout.reconfigure(encoding="utf-8")


def show_day(sa, md):
    """기간 버튼 → 기간 칸 2개에 md → 조회. 화면지도 22 의 SABK0103 방식(칸 클릭 → 월일 4자리 → Tab)."""
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1200)
    boxes = sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^2026\.")))
    if boxes.count() != 2:
        raise SystemExit(f"기간 칸 {boxes.count()}개 — 멈춤")
    for k in range(2):
        boxes.nth(k).click(); sa.wait_for_timeout(500)
        sa.keyboard.type(md, delay=100); sa.keyboard.press("Tab"); sa.wait_for_timeout(700)
    got = [t.strip().splitlines()[0].strip() for t in boxes.all_inner_texts()]
    want = f"2026.{md[:2]}.{md[2:]}"
    if got != [want, want]:
        raise SystemExit(f"기간 칸이 {got} — {want} 아님, 멈춤")
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").last.click()
    sa.wait_for_timeout(4000)
    rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    bad = [r.get("da_date") for r in rows if r.get("da_date") and str(r["da_date"]) != f"2026{md}"]
    if bad:
        raise SystemExit(f"다른 날 줄이 섞임 {set(bad)} — 멈춤")
    return rows


if __name__ == "__main__":
    md = sys.argv[1]
    assert re.fullmatch(r"\d{4}", md)
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        sa = [x for x in c.pages if "SABK0102" in x.url and "도화기술" in x.locator("body").inner_text()[:3000]]
        assert len(sa) == 1
        sa = sa[0]
        rows = show_day(sa, md)
        json.dump(rows, open(os.path.join(HERE, f"gl_day_{md}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        sa.screenshot(path=os.path.join(HERE, f"gl_day_{md}.png"))
        for i, r in enumerate(rows):
            if r.get("nm_remark") == "급여등지급" or r.get("cd_acctit") in ("80200", "80900"):
                print(i, r.get("no_acct"), r.get("ty_gubn"), r.get("cd_acctit"), r.get("nm_acctit"), r.get("cd_trade"), r.get("nm_trade"), "금액", len(str(r.get("mn_bungae1") or r.get("mn_bungae2") or "")), "자리", "sq", r.get("sq_acttax2"), r.get("sq_bungae"))
        print("전체 줄", len(rows))



