"""명단 번호들: SWSM0301 예수금 내역 m월 → '급여자료로 반영하기' → 확인 → 반영 창(귀속월 m, 항목: 건강·고용 기본, 국민연금은 --nps) → 반영하기 → 재조회 차액.
사용: reflect_one.py 10 19 17 [--nps]"""
import sys, os, re, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_ins_deduct_check_axtax as w
import wehago_notice_axtax as wn
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
m = 12
NPS = "--nps" in sys.argv
rows = [int(a) for a in sys.argv[1:] if a.isdigit()]

def lab(d, t):
    return d.locator("label:visible").filter(has_text=t).first

def on(d, t):   # 체크되면 label 안에 파란 체크(polygon)가 생김 — input.checked 는 늘 false (2026-12-21)
    return lab(d, t).locator("polygon").count() > 0

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(wn.CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for idx in rows:
        _, name, biz = wn.load_targets({idx})[0]
        for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
        ks = w.candidates(main, biz, name)
        if len(ks) != 1:
            print(idx, f"검색 후보 {len(ks)}개 — 건너뜀"); continue
        sa = w.open_yesu(c, main, biz, ks[0], 2026)
        if isinstance(sa, str):
            print(idx, sa); continue
        try:
            q = w.query(sa, 2026, m)
            before = {k: v[2] for k, v in w.diffs(w.pick(q[0], m)).items()}
            sa.locator("button:visible", has_text="급여자료로 반영하기").click(); sa.wait_for_timeout(2500)
            d0 = sa.locator(DLG).filter(has_text="급여자료입력의 공제 금액으로 반영합니다")
            assert d0.count() == 1, "첫 확인 창 없음"
            d0.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).click(); sa.wait_for_timeout(3000)
            d = sa.locator(DLG).filter(has_text="급여자료입력 반영 항목")
            assert d.count() == 1, "반영 창 없음"
            d.locator("div.fakebutton:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1200)
            sa.locator("button:visible", has_text=re.compile(rf"^{m}월$")).last.click(); sa.wait_for_timeout(1200)
            assert f"2026.{m}" in d.inner_text().replace(" ", "") or d.locator("span.fakeinput:visible").first.inner_text().strip() == f"2026.{m}", "귀속월 안 바뀜"
            if "--dump" in sys.argv:
                print(d.evaluate("e=>[...e.querySelectorAll('input[type=checkbox]')].map(i=>{const l=i.closest('label');return [l.innerText.slice(0,8),[...l.querySelectorAll('*')].map(x=>{const c=getComputedStyle(x);return x.tagName+':'+c.backgroundColor+'/'+c.borderColor+'/'+c.fill+'/'+c.color}).join(' | ')]})"))
                sa.screenshot(path=os.path.join(D, f"rf_dump_{idx}.png"))
                d.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).click(); continue
            st = {t: on(d, t) for t in ("건강보험, 장기요양보험", "고용보험", "국민연금")}
            want = {"건강보험, 장기요양보험": True, "고용보험": True, "국민연금": NPS}
            for t in st:
                if st[t] != want[t]:
                    lab(d, t).click(); sa.wait_for_timeout(400)
            st2 = {t: on(d, t) for t in st}
            if st2 != want:
                sa.screenshot(path=os.path.join(D, f"rf_bad_{idx}.png"))
                d.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).click()
                print(idx, "체크 상태가 원하는 대로 안 됨 — 취소", st2); continue
            d.locator("button:visible", has_text="반영하기").click(); sa.wait_for_timeout(4000)
            msg = [x.inner_text()[:60] for x in sa.locator(DLG).all()]
            for b in sa.locator(DLG).locator("button:visible", has_text=re.compile(r"^\s*확인")).all(): b.click(); sa.wait_for_timeout(1500)
            q = w.query(sa, 2026, m)
            after = {k: v[2] for k, v in w.diffs(w.pick(q[0], m)).items()}
            print(idx, "창", msg, "| 전 차액 있는 보험", [k for k, v in before.items() if v], "→ 뒤 차액 있는 보험", [k for k, v in after.items() if v], "차액사원", sum(str(e.get("yn_cha")) == "1" for e in q[1]), flush=True)
        except Exception as e:
            sa.screenshot(path=os.path.join(D, f"rf_err_{idx}.png"))
            print(idx, "오류", (str(e).splitlines() or [repr(e)])[0][:120])
        finally:
            sa.close()
        time.sleep(3)
