"""본점 통장(SAAC0107) 지난 기수 읽기(읽기만). 기수 버튼은 안 누르고 조회(select) 요청 본문의 기간·gisu·ym_insa 만 이 탭에서 바꿈. → bank_past.json"""
import sys, re, os, json, collections; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
H = os.path.dirname(os.path.abspath(__file__)); PAT = re.compile(r"saac0107/tab1/top/search/select")
P = [(3, "20250701", "20260630"), (2, "20240701", "20250630"), (1, "20230701", "20240630"), (1, "20190101", "20230630")]
CLICK = "()=>{const b=[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&b.innerText.trim()=='조회');if(!b.length)return 0;b[0].click();return b.length}"
def body(b, g, a, z):
    for k, v in (("da_sdate", a), ("da_edate", z), ("gisu", g), ("ym_insa", a[:4])):
        b, n = re.subn(rf"(^|&){k}=[^&]*", rf"\g<1>{k}={v}", b)
        if n != 1: raise SystemExit(f"{k} {n}개 — 멈춤")
    return b
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    T = [x for x in c.pages if "SAAC0107" in x.url and x.title().endswith(" - 세무법인 역삼")]
    if len(T) != 1: raise SystemExit(f"본점 통장 탭 {len(T)}개")
    s = T[0]; out = {}
    for g, a, z in P:
        s.route(PAT, lambda r: r.continue_(post_data=body(r.request.post_data, g, a, z)))
        try:
            with s.expect_response(PAT, timeout=20000) as rr: n = s.evaluate(CLICK)
            js = rr.value.json()
        except Exception as e: print(a, z, "실패", str(e)[:150]); continue
        finally: s.unroute(PAT)
        R = js if isinstance(js, list) else next((v for v in js.values() if isinstance(v, list)), [])
        R = [x for x in R if isinstance(x, dict)]
        out[a] = [{k: x.get(k) for k in ("da_sbook", "deposit_amount", "withdraw_amount", "deal_abstract")} for x in R]
        d = [str(x.get("da_sbook")) for x in R if x.get("da_sbook")]
        print(a, z, rr.value.status, "줄", len(R), min(d, default=""), max(d, default=""), "카드자동집금", collections.Counter(str(x["da_sbook"])[:6] for x in R if "카드자동집금" in str(x.get("deal_abstract"))), "" if R else (list(js)[:8] if isinstance(js, dict) else ""), list(R[0])[:30] if R and a == P[0][1] else "", flush=True)
        s.wait_for_timeout(2000)
json.dump(out, open(os.path.join(H, "bank_past.json"), "w", encoding="utf-8"), ensure_ascii=False)
