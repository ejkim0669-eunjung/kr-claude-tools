"""태그등록 창: '김은정법인' 칩 X → '김은정법인사업자' 입력 → 칩 확인 → [등록] → 검색 확인."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from wehago_new_client_axtax import search_count
from playwright.sync_api import sync_playwright
CHIPS = """()=>{const h=[...document.querySelectorAll('*')].find(e=>e.offsetParent&&e.children.length===0&&(e.innerText||'').trim()==='태그등록');
 let d=h;for(let i=0;i<6&&d;i++){if(d.innerText.includes('수임처정보')&&d.innerText.includes('회사등록'))break;d=d.parentElement}
 const lab=[...d.querySelectorAll('*')].find(e=>e.children.length===0&&(e.innerText||'').trim()==='회사등록').getBoundingClientRect().y;
 return [...d.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&/김은정|원천|엣지/.test(e.innerText||'')&&e.getBoundingClientRect().y<lab)
  .map(e=>{const s=e.nextElementSibling||e.parentElement.nextElementSibling;const b=(s||e).getBoundingClientRect();return [(e.innerText||'').trim(),b.x+b.width/2,b.y+b.height/2,!!s]})}"""
with sync_playwright() as p:
    m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
    ch = m.evaluate(CHIPS); print("칩:", [c[0] for c in ch])
    assert [c[0] for c in ch] == ["김은정법인"] and ch[0][3], ch
    m.mouse.click(ch[0][1], ch[0][2]); time.sleep(0.6)
    print("지운 뒤:", [c[0] for c in m.evaluate(CHIPS)])
    lab = m.locator("text=수임처정보 >> visible=true").first.bounding_box()
    m.mouse.click(lab["x"] + 200, lab["y"] + lab["height"] + 40); time.sleep(0.4)
    m.keyboard.type("김은정법인사업자", delay=60); m.keyboard.press("Enter"); time.sleep(0.8)
    now = [c[0] for c in m.evaluate(CHIPS)]; print("넣은 뒤:", now)
    assert now == ["김은정법인사업자"], now
    b = m.locator("button:has-text('등록') >> visible=true").filter(has_text=__import__("re").compile("^등록$"))
    assert b.count() == 1; b.first.click(); time.sleep(2)
    print("선앤선 검색:", search_count(m, "6118803751"),
          "| 줄 글자:", [l for l in m.locator("li:has-text('611-88-03751') >> visible=true").first.inner_text().split("\n") if "김은정" in l])
    print("김은정법인사업자 검색:", search_count(m, "김은정법인사업자"))
