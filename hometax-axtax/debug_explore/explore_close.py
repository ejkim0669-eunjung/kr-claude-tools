# 조사용(조회만): 마감 4화면이 받는 응답 주소·칸 이름 확인. 마감 버튼은 누르지 않는다.
import sys, os, re, json, time
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import alive_dialogs, close_alerts
from wehago_paystmt_close_axtax import open_company, set_period
from wehago_payroll_check_axtax import CDP
sys.stdout.reconfigure(encoding="utf-8")
OUT = r"C:\hometax-axtax\debug_explore\마감조사"
os.makedirs(OUT, exist_ok=True)
biz, want = sys.argv[1], sys.argv[2]
SCREENS = sys.argv[3].split(",")  # 예: SWHM0101,SWBU0111,SWET0108,SWET0105
GROUP = {"SWHM0101": "menu_1", "SWBU0111": "menu_8", "SWET0108": "menu_8", "SWET0105": "menu_8"}


def keys_of(j, depth=0):
    if isinstance(j, dict):
        return {k: (keys_of(v, depth + 1) if depth < 1 else type(v).__name__) for k, v in j.items()}
    if isinstance(j, list):
        return [f"list[{len(j)}]", keys_of(j[0], depth) if j else None]
    return type(j).__name__


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(mains) != 1:
        raise SystemExit(f"메인 탭 {len(mains)}개")
    main = mains[0]
    for scr in SCREENS:
        main.bring_to_front()
        sa, why = open_company(c, main, biz, want, scr)
        if not sa:
            print(scr, "열기 실패", why); continue
        got = []
        sa.on("response", lambda r: got.append(r) if scr.lower() in r.url else None)
        try:
            if scr != "SWHM0101":
                print(scr, "기간:", set_period(sa, int(sys.argv[4]), int(sys.argv[5])))
                print(scr, "창닫기:", close_alerts(sa))
                sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click(); sa.wait_for_timeout(4000)
                print(scr, "조회뒤 창:", close_alerts(sa))
            else:
                sa.get_by_role("button", name="하반기", exact=True).click(); sa.wait_for_timeout(4000)
            sa.screenshot(path=os.path.join(OUT, f"{scr}_열림.png"))
            print(scr, "제목:", sa.locator("h1:visible").all_inner_texts()[:2])
            print(scr, "버튼:", [t for t in sa.locator("button:visible").all_inner_texts() if t.strip() in ("마감", "마감해제", "조회", "하반기")])
            print(scr, "날짜칸:", sa.locator("span.fakeinput:visible, div.fake_inputbox:visible").all_inner_texts()[:4])
            print(scr, "드롭다운:", sa.locator("select:visible").evaluate_all("a=>a.map(s=>[...s.options].map(o=>o.text))")[:3])
            print(scr, "창:", [d.inner_text()[:60] for d in alive_dialogs(sa)])
        except Exception as e:
            print(scr, "오류", str(e).splitlines()[0][:120])
        for r in got:
            try:
                j = r.json()
            except Exception:
                continue
            name = re.sub(r"\W", "_", r.url.split("/smarta/")[-1].split("?")[0])[:60]
            json.dump(j, open(os.path.join(OUT, f"{scr}_{name}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            print(" ", r.request.method, r.url.split("/smarta/")[-1][:140])
            print("   ", json.dumps(keys_of(j), ensure_ascii=False)[:400])
        sa.close(); time.sleep(3)
