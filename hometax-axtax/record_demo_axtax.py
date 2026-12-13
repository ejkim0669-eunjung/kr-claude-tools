"""사람 시연 기록기 — 9333 크롬에 붙어 클릭·선택·화면 이동·쓰기 요청 주소를 기록한다.
python -I record_demo_axtax.py 이름   → debug_explore/시연_이름_시각/ 에 log.txt + 클릭마다 png
끝내기: 같은 폴더에 STOP 파일을 만든다.
안전: 입력칸 값은 읽지 않고 "입력됨" 만 남긴다. 비밀번호 칸은 값을 읽는 코드가 없다.
      보이는 비밀번호 칸이나 로그인 주소가 나오면 기록을 통째로 멈춘다.
"""
import sys, time, re
from datetime import datetime
from pathlib import Path
from playwright.sync_api import sync_playwright

INSTALL = r"""() => {
  if (window.__rec) return;
  window.__rec = [];
  const mask = s => (s || '').replace(/\s+/g, ' ').trim().slice(0, 40).replace(/\d[\d -]{6,}\d/g, '#').replace(/\d{5,}/g, '#');  // 하이픈 낀 카드·계좌번호도 가림(2026-12-12)
  const target = el => el.closest('button,a,li,[role=button],[role=tab],[role=menuitem],input,select,textarea,label') || el;
  const desc = el => {
    const d = {tag: el.tagName, id: el.id || '', cls: (typeof el.className === 'string' ? el.className : '').slice(0, 80)};
    if (el.tagName === 'INPUT') { d.type = el.type; d.name = el.name || ''; d.ph = el.placeholder || ''; }
    else d.text = mask(el.innerText || el.title || el.getAttribute('aria-label'));
    return d;
  };
  document.addEventListener('click', e => {
    window.__rec.push({ev: 'click', x: e.clientX, y: e.clientY, el: desc(target(e.target))});
  }, true);
  document.addEventListener('change', e => {
    const el = e.target, r = {ev: 'change', el: desc(el)};
    if (el.tagName === 'SELECT') r.val = mask(el.options[el.selectedIndex] && el.options[el.selectedIndex].text);
    else if (el.type === 'checkbox' || el.type === 'radio') r.val = el.checked ? '켜짐' : '꺼짐';
    else if (el.type !== 'password') r.val = '입력됨';
    window.__rec.push(r);
  }, true);
  document.addEventListener('keydown', e => {
    if (e.key.length > 1 && !['Shift','Control','Alt','Meta','Backspace','CapsLock'].includes(e.key))
      window.__rec.push({ev: 'key', key: e.key, el: desc(target(e.target))});
  }, true);
}"""

DRAIN = "() => { const r = window.__rec || []; window.__rec = []; return r; }"
# 위하고 전자신고 파일 비밀번호 칸은 type=text + '비밀번호를 입력해주세요.' 글자라 그것도 잡는다 (값은 안 읽음)
LOGIN = """() => [...document.querySelectorAll('input[type=password], input[placeholder*="비밀번호"], span.fakeinput')]
  .some(i => i.offsetParent !== null && (i.tagName === 'INPUT' || (i.innerText || '').includes('비밀번호')))"""


def main():
    name = sys.argv[1] if len(sys.argv) > 1 else "시연"
    out = Path(__file__).parent / "debug_explore" / f"시연_{name}_{datetime.now():%m%d_%H%M%S}"
    out.mkdir(parents=True)
    log = (out / "log.txt").open("a", encoding="utf-8")
    n = 0

    def w(s):
        line = f"{datetime.now():%H:%M:%S} {s}"
        print(line, flush=True)
        log.write(line + "\n"); log.flush()

    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        seen_url = {}

        def on_req(r):
            # 쓰기로 짐작되는 요청은 주소만 남긴다 (본문은 읽지 않음)
            if r.method != "GET" and "wehago" in r.url:
                w(f"[요청] {r.method} {r.url.split('?')[0]}")

        hooked = set()
        w(f"기록 시작 → {out}")
        while not (out / "STOP").exists():
            for pg in ctx.pages:
                if id(pg) not in hooked:
                    hooked.add(id(pg)); pg.on("request", on_req)
                if pg.is_closed():
                    continue
                if re.search(r"login|auth", pg.url, re.I):
                    w(f"★로그인 화면 감지 — 기록을 멈춥니다 ({pg.url.split('?')[0]}). 로그인은 사람이 하세요.")
                    return
                if seen_url.get(id(pg)) != pg.url:
                    seen_url[id(pg)] = pg.url
                    w(f"[화면] {pg.url[:160]}")
                clicked = False
                for fr in pg.frames:
                    try:
                        if fr.evaluate(LOGIN):
                            w("★비밀번호 칸 감지 — 기록을 멈춥니다. 로그인·인증은 사람이 하세요.")
                            return
                        fr.evaluate(INSTALL)
                        for r in fr.evaluate(DRAIN):
                            w(f"[{r['ev']}] {r}  frame={fr.url.split('?')[0][-60:]}")
                            clicked |= r["ev"] == "click"
                    except Exception:
                        pass  # 다시 그려지는 중인 frame
                if clicked:
                    time.sleep(0.8)
                    n += 1
                    try:
                        pg.screenshot(path=str(out / f"{n:03d}.png"))
                        w(f"  → 캡처 {n:03d}.png")
                    except Exception as e:
                        w(f"  → 캡처 실패 {e}")
            time.sleep(0.3)
        w("STOP 파일 — 기록 끝")


if __name__ == "__main__":
    main()
