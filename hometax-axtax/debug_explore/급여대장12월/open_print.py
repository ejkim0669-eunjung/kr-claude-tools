"""명단 번호 1곳: 이전 SmartA 탭 닫기 → 급여자료입력 12월 지급일 고르기·조회 → '급여대장' 화면 → 인쇄 아이콘. 회사 폴더 경로를 마지막 줄에 찍음."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_notice_axtax as wn
from wehago_autoslip_send_axtax import norm
from wehago_paystmt_sheet_axtax import open_screen, paydays, CDP
B = r"C:\Users\admin\Desktop\사회보험_2026년12월"
idx = int(sys.argv[1])
_, name, biz = wn.load_targets({idx})[0]
folder = [d for d in os.listdir(B) if os.path.isdir(os.path.join(B, d)) and norm(d) == norm(name)]
if len(folder) != 1:
    sys.exit(f"사회보험 폴더 {len(folder)}개 — 멈춤")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    for x in c.pages:
        if "smarta" in x.url: x.close()
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    for x in main.locator("button.mainDialog2__close:visible").all(): x.click(); main.wait_for_timeout(800)
    sa, why = open_screen(c, main, biz, "")
    if not sa: sys.exit(f"열기 실패: {why}")
    d, rows = paydays(sa, 2026, 12)
    if not d or len(rows) != 1: sys.exit(f"12월 지급일 {rows if not d else len(rows)} — 멈춤")
    d.get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
    if sa.get_by_text("작업년도 보다 이후의 년도입니다").count():   # 지급일이 다음 해(21번 2027-01-15)일 때 (2026-12-21)
        sa.locator("._isDialog:visible").get_by_role("button", name="확인").click(); sa.wait_for_timeout(1500)
    sa.locator("button:visible", has_text=re.compile("^조회$")).last.click(); sa.wait_for_timeout(4000)
    fi = sa.locator("span.fakeinput:visible").all_inner_texts()
    if fi[0].strip() != "2026.12" or not fi[2].startswith("2026.12") and not fi[2].startswith("2027"):
        sys.exit(f"조건 이상 {fi[:3]}")
    sa.locator("button:visible", has_text=re.compile(r"^\s*급여대장\s*$")).first.click(); sa.wait_for_timeout(5000)
    icons = sa.evaluate("""() => [...document.querySelectorAll('button.WSC_LUXButton')].filter(b=>{const r=b.getBoundingClientRect();return r.top<90&&r.left>300&&r.width>0&&!b.innerText.trim()})
        .map(b=>{const r=b.getBoundingClientRect();return [Math.round(r.left),Math.round(r.top+r.height/2),(b.innerHTML.match(/(-?\\d+)px (-?\\d+)px/)||[''])[0]]})""")
    pr = [i for i in icons if i[2] == "0px -505px"]
    if len(pr) != 1: sys.exit(f"인쇄 아이콘 {len(pr)}개")
    sa.mouse.click(pr[0][0] + 10, pr[0][1]); sa.wait_for_timeout(5000)
    print("지급일", rows[0]["dt_pay"], "인원", rows[0]["num"])
    print("FOLDER=" + os.path.join(B, folder[0]))
