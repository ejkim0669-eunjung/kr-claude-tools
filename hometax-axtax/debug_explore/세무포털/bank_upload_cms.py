# 본점 세무법인 역삼 통장 '엑셀서식 불러오기'로 CMS 업로드 파일 올리기. 인자 없이=파일·계좌만 넣고 미리보기 찍고 취소, --apply=확인까지
import sys, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
FILE = r"C:\hometax-axtax\세무포털_미수금\위하고업로드\CMS_202612_위하고업로드.xls"
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\011029150996\scratchpad\up_{}.png"
APPLY = "--apply" in sys.argv
mask = lambda s: re.sub(r"\d{6,}", "#", s)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sc = [x for x in c.pages if "SAAC0107" in x.url and x.title().endswith(" - 세무법인 역삼")]
    assert len(sc) == 1, len(sc); sc = sc[0]
    if sc.locator("input[type=password]").count(): raise SystemExit("로그인 화면")
    sc.bring_to_front()
    sc.locator("button#collect:visible").first.click(); sc.wait_for_timeout(1500)
    sc.locator("li:visible, a:visible, button:visible").filter(has_text=re.compile(r"^\s*엑셀서식 불러오기\s*$")).last.click(); sc.wait_for_timeout(2500)
    dlg = sc.locator("[class*=Dialog]:visible").filter(has_text="통장 엑셀 업로드").last
    dlg.locator("input[type=file]").set_input_files(FILE); sc.wait_for_timeout(3000)
    # 금융기관 칸: 코드 치고 Enter → 코드도움 창이면 하나뿐일 때 확인
    prev = sc.evaluate("()=>{const g=Grids.getActiveGrid(); return g?g.getDataProvider().getJsonRows(0,-1):null}")
    print("미리보기 줄", len(prev or []), "입금 자릿수", [len(str(int(float(str(v).replace(',','')))) ) for r in (prev or []) for k,v in r.items() if 'in' in k.lower() and v not in (None,'',0)][:8])
    print("칸 이름", list(prev[0].keys()) if prev else None)
    sc.screenshot(path=SHOT.format(1))
    dl = sc.locator("[class*=Dialog]:visible")
    for k in range(dl.count()):
        print("창", k, mask(dl.nth(k).inner_text())[:600].replace("\n", " | "))
    grid = sc.evaluate("()=>{const g=Grids.getActiveGrid(); return g?g.getDataProvider().getJsonRows(0,-1).length:null}")
    print("활성 그리드 줄", grid)
    if not APPLY:
        print("미리보기만 — 취소 안 하고 멈춤(화면 상태를 보고 다음 단계)")
