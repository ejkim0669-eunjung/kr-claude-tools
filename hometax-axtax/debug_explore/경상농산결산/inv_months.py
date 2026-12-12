# -*- coding: utf-8 -*-
"""홈택스 '전자(세금)계산서 합계표조회' (세무대리 공통, menuAtag_0602050000) 월별 총합계 읽기 — 조회만.
전제: 홈택스 탭이 그 화면이고 거래처가 이미 전환돼 있음(화면 '[ 현재 조회되는 사업자는 …]' 끝 4자리로 확인).
사용: python -I inv_months.py 사업자번호끝4 시작월 끝월   → inv\합계표_YYYYMMDD.json (금액은 파일에만)"""
import sys, os, json, re, time, random, datetime
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
TAIL, M1, M2 = sys.argv[1], int(sys.argv[2]), int(sys.argv[3])
P = "#mf_txppWframe_"
CLSF = {"전자세금계산서": "radioEtxivClsfCd_input_0", "전자계산서": "radioEtxivClsfCd_input_1"}
GUBUN = {"매출": "radio7_input_0", "매입": "radio7_input_1"}
SUM_JS = """() => { const t=[...document.querySelectorAll('#mf_txppWframe table')].find(t=>(t.offsetWidth||t.offsetHeight)&&/총합계/.test(t.textContent));  // 표 설명은 숨김이라 textContent
  if(!t) return null; const rows=[...t.querySelectorAll('tr')].map(r=>[...r.children].map(c=>c.innerText.trim()));
  return rows; }"""

def stop(msg): raise SystemExit("[멈춤] " + msg)

def check(h):
    if h.locator("input[type=password]:visible").count(): stop("로그인 화면")
    who = h.locator("#mf_txppWframe").inner_text()
    m = re.search(r"현재 조회되는 사업자는\s*([\d-]+)", who)
    if not m or not m.group(1).replace("-", "").endswith(TAIL): stop("조회 중인 사업자가 다름")

def click_radio(h, rid, wait=2500):
    el = h.locator(P + rid)
    if not el.is_checked():
        h.evaluate("id => document.getElementById(id).click()", P[1:] + rid); h.wait_for_timeout(wait)
        if not el.is_checked(): stop(f"선택이 안 됨: {rid}")

def query(h, clsf, gubun, m, dialogs):
    click_radio(h, CLSF[clsf], 6000);  # 분류를 바꾸면 화면이 통째로 다시 그려짐
    click_radio(h, GUBUN[gubun]); click_radio(h, "radio5_input_1")  # 월별
    h.select_option(P + "selectbox6", "2026"); h.select_option(P + "selectbox7", f"{m:02d}월"); h.wait_for_timeout(500)
    # 칸을 비우면 화면이 다시 안 그려서(2026-12-07 확인) 대신 조회 응답이 실제로 왔는지 기다린다
    n0 = len(dialogs)
    with h.expect_response(lambda r: r.request.method == "POST" and r.request.resource_type in ("xhr", "fetch"), timeout=20000):
        h.evaluate("id => document.getElementById(id).click()", P[1:] + "trigger23")
    for _ in range(30):   # 분류를 바꾼 직후엔 표가 늦게 채워진다
        h.wait_for_timeout(500)
        if len(dialogs) > n0: stop(f"화면 메시지: {dialogs[-1]}")
        rows = h.evaluate(SUM_JS)
        if rows and all(c != "" for r in rows[1:] for c in r): break
    else: stop(f"{clsf} {gubun} {m}월: 합계표 빈칸")
    title = h.locator(P + "textbox922").inner_text().replace(" ", "")
    if clsf.replace("전자", "") not in title or f"({gubun})" not in title: stop(f"제목이 조건과 다름: {title}")
    period = h.locator("#mf_txppWframe").inner_text()
    if f"2026-{m:02d}-01" not in period: stop(f"거래기간이 {m}월이 아님")
    head, total = rows[0], next(r for r in rows if r[0] == "합계")
    return {k: int(v.replace(",", "")) for k, v in zip(head[1:], total[1:])}

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    hs = [pg for pg in c.pages if "hometax.go.kr" in pg.url]
    if len(hs) != 1: stop(f"홈택스 탭 {len(hs)}개")
    h = hs[0]; dialogs = []
    h.on("dialog", lambda d: (dialogs.append(d.message), d.accept()))
    check(h)
    path = os.path.join(HERE, "inv", f"합계표_{datetime.date.today():%Y%m%d}.json")
    out = json.load(open(path, encoding="utf-8")) if os.path.exists(path) else {}   # 같은 날 끊긴 곳부터 이어서
    for clsf in CLSF:
        for gubun in GUBUN:
            for m in range(M1, M2 + 1):
                key = f"{clsf}|{gubun}|{m:02d}"
                if key in out: continue
                r = query(h, clsf, gubun, m, dialogs); check(h)
                out[key] = r
                json.dump(out, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
                print(clsf, gubun, f"{m}월", {k: (v if k in ("매출처수", "매입처수", "매수") else f"{len(str(abs(v)))}자리") for k, v in r.items()})
                time.sleep(random.uniform(2, 4))
    print("저장:", path, len(out), "건")
