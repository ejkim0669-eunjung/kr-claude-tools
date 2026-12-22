"""열린 범위 달력: 왼쪽(2026.12) 4일 → 31일 → 달력 '확인'. 수임처 생성 누르지 않음."""
import sys, time; sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main
from playwright.sync_api import sync_playwright
JS = """(t)=>{
 const pop=[...document.querySelectorAll('div')].filter(e=>e.offsetParent&&e.innerText.includes('선택 기간')&&e.innerText.includes('2026.12')).sort((a,b)=>a.innerText.length-b.innerText.length)[0];
 if(!pop) return null;
 const c=[...pop.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()===t).map(e=>e.getBoundingClientRect());
 c.sort((a,b)=>a.x-b.x||a.y-b.y); return c.map(r=>[r.x+r.width/2,r.y+r.height/2]);}"""
if __name__ == "__main__":
 with sync_playwright() as p:
      m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
      four = m.evaluate(JS, "4"); end = m.evaluate(JS, "31")
      print("4 후보", four, "31 후보", end)
      # 왼쪽 달력의 첫째 줄 4(가장 왼쪽·위), 왼쪽 달력의 31(가장 왼쪽)
      m.mouse.click(*four[0]); time.sleep(0.5); m.mouse.click(*end[0]); time.sleep(0.5)
      ok = m.evaluate(JS, "확인"); print("확인 후보", ok); m.mouse.click(*ok[-1]); time.sleep(0.8)
      pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
      txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
      print("시작", txt(0), "끝", txt(1), "기수", m.locator("#entCnt").input_value())
      m.screenshot(path=r"debug_explore\수임처등록\ready.png")
