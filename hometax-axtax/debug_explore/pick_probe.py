# 위하고 메인 검색 결과 조사(읽기만): 사업자번호로 검색 → '회계' 버튼 줄마다 상호 같음 여부·'김은정' 꼬리표 여부·줄 글 길이, 찍기. 아무것도 안 누름.
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1])
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    box = m.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(t[3]); box.press("Enter"); m.wait_for_timeout(3000)
    btns = m.locator("button.btn_quick:visible", has_text="회계")
    print("명단", row, t[1], "'회계' 버튼", btns.count())
    for i in range(btns.count()):
        r = btns.nth(i).evaluate("e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}")
        first = re.split(r"\d{3}-\d{2}-\d{5}", r)[0]
        biz = re.findall(r"\d{3}-\d{2}-\d{5}", r)
        print(" 메인", "메인" in r, "대표50%", "대표50%" in r, "비대표", "비대표" in r, "길이", len(r))
        print(f" 줄{i}: 상호 {'같음' if w.norm(first)==w.norm(t[2]) else '다름'}, 사업자번호 {'같음' if biz and biz[0].replace('-','')==t[3].replace('-','') else '다름/없음'}, 김은정 {'있음' if '김은정' in r else '없음'},",
              "기타 낱말", [x for x in re.split(r"\s+", re.sub(r"\d{3}-\d{2}-\d{5}", "", r.replace(first, ""))) if x and len(x) <= 6 and not re.fullmatch(r"[가-힣]{2,4}", x)][:15])
    m.screenshot(path=rf"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\pick_{row}.png")
