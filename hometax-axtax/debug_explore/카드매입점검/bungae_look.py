# -*- coding: utf-8 -*-
"""매입매출전표(SABK0103) 줄의 실제 분개 읽기 — ★읽기만(줄 선택만). 에이블 sabk0103_bungae.py 를 회사·전표 인자로 바꾼 것.
  python -I read_bungae_firm.py 회사 YYYYMMDD:전표번호|상호글자(빈칸 없이) … 
  회사=사업자번호 로 주면 이름이 겹치는 회사도 됨(예 허장원=번호). 일반전표 건수도 다시 읽고, 새로 연 탭은 닫는다.  → 같은 폴더 분개_<회사>.json (금액은 파일에만, 화면엔 계정·차대·합 대조만)"""
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
import ilove_slip_axtax as L
W.FIRM, _, BIZ = sys.argv[1].partition('=')
if BIZ: W.biz_no = lambda: BIZ
T = [a.split(":") for a in sys.argv[2:]]
L.YEAR = int(T[0][0][:4])
n = lambda v: int(float(v or 0))
out, bad = {}, 0
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    old = set(c.pages); sa = W.open_slip(c); sa.bring_to_front(); new = sa not in old
    if W.FIRM not in sa.title():
        raise SystemExit(f"탭 제목에 {W.FIRM} 없음 — 멈춤")
    gl = [r for r in W.show_period(sa, "0101", "1231") if r.get("da_date")]
    print("일반전표", len(gl), "줄"); out["일반전표"] = gl
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    L.cancel_cfg(sa)
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    for m in sorted({int(d[4:6]) for d, _ in T}):
        rows, _ = L.query(sa, m); sa.wait_for_timeout(2000)
        for d, no in [t for t in T if int(t[0][4:6]) == m]:
            hit = [r for r in rows if str(r["da_date"]) == d and (str(n(r["no_acct"])) == no or not no.isdigit() and no in str(r["nm_trade"]).replace(" ", ""))]
            if len(hit) != 1:
                print(d, no, f"줄 {len(hit)}개 — 건너뜀"); bad += 1; continue
            h = hit[0]; sq = h["sq_acttax1"]; i = L.row_index(sa, sq)
            if i < 0:
                print(d, no, "그리드에 없음 — 건너뜀"); bad += 1; continue
            if L.ev(sa, f"()=>{L.G}.getCurrent().dataRow") == i:   # 이미 선택된 줄이면 응답이 안 옴 → 다른 줄 갔다 온다
                L.ev(sa, f"()=>{L.G}.setCurrent({{dataRow:{i - 1 if i else 1},column:'nm_trade'}})"); sa.wait_for_timeout(1500)
            with sa.expect_response(lambda r: f"/smarta/sabk0103/{sq}/" in r.url and r.request.method == "GET", timeout=15000) as rr:
                L.ev(sa, f"()=>{L.G}.setCurrent({{dataRow:{i},column:'nm_trade'}})")
            b = json.loads(rr.value.body()); lines = b["resultData"] if isinstance(b, dict) else b
            dr, cr = sum(n(l.get("mn_bungae1")) for l in lines), sum(n(l.get("mn_bungae2")) for l in lines)
            out[f"{d}:{no}"] = dict(head={k: h.get(k) for k in ("nm_trade", "nm_good", "mn_mnam", "mn_vat", "mn_sum", "nm_acctit", "ty_mth2")}, lines=lines)
            print(d, no, h.get("nm_trade"), "| 차대 같음" if dr == cr and dr else "| ★차대 다름", "| 합계=전표" if dr == n(h.get("mn_sum")) else "| 합계≠전표", "| 유형", h.get("ty_mth2"), "| 전표번호", h.get("no_acct"), "| 고침", h.get("dt_modify"), {k: v for k, v in h.items() if "modify" in k or "insert" in k})
            for l in lines:
                print("    ", "차" if n(l.get("mn_bungae1")) else "대", l.get("cd_acctit"), l.get("nm_acctit"), "|", l.get("nm_trade"), "|", l.get("nm_remark"))
            sa.wait_for_timeout(2000)
    if new: sa.close()
json.dump(out, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), f"분개_{W.FIRM}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
print("읽음", len(out) - 1, "못 읽음", bad)
