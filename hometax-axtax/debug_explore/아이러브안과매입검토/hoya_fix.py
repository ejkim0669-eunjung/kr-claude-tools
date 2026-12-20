# 아이러브안과 HOYA Vivinex 3줄 분개 차변 20600 의료기기 → 17200 의약품 (2026-12-19 사용자 지시, 일회용 — 케이엔태경 sabk_fix.py 본뜸)
# python -I sabk_fix.py           미리보기(쓰기 없음)
# python -I sabk_fix.py --apply   ★'실제 수정' 뒤에만. 아래 분개 표의 20600 줄 계정 칸만 W.edit, 다른 줄 눌러 확정 → 재조회 확인
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과"; L.YEAR = 2026
TODO = [(9, "20260930", "50008", "172", "17200", "의약품"),
        (10, "20261031", "50013", "172", "17200", "의약품"),
        (11, "20261130", "50012", "172", "17200", "의약품")]
apply = "--apply" in sys.argv
OLD = "20600"
LOW = (800, 569)
TOP = (320, 265)   # 위 표 첫 줄 품명 칸(누르기만, 편집 안 함). LOW = 아래 분개 표 첫 줄 근처(css 좌표, 화면 폭 1536)
d = lambda v: f"{len(str(abs(int(v or 0))))}자리" if int(v or 0) else "0"


def open_entry(sa, m, dt, no):
    rows, _ = L.query(sa, m)
    i = [k for k, r in enumerate(rows) if str(r.get("da_date")) == dt and str(int(r.get("no_acct"))) == no]
    if len(i) != 1:
        raise SystemExit(f"{dt} {no} 위 표 줄 {len(i)}개 — 멈춤")
    sa.mouse.click(*TOP); sa.wait_for_timeout(1200)   # 위 표를 활성으로
    if not sa.evaluate("() => Grids.getActiveGrid().getColumns().some(c => c.name === 'nm_good')"):
        raise SystemExit("위 표가 활성이 아님 — 멈춤")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(2500)
    sa.mouse.click(*LOW); sa.wait_for_timeout(1500)
    low = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    real = [r for r in low if r.get("no_acct")]
    if not real or any(str(r.get("no_acct")) != no or str(r.get("da_date")) != dt for r in real):
        raise SystemExit(f"{dt} {no}: 아래 표가 그 전표 분개가 아님 — 멈춤")
    return low


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    if "SABK0103" not in sa.url:
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    for m, dt, no, new3, new, nm in TODO:
        low = open_entry(sa, m, dt, no)
        idx = [k for k, r in enumerate(low) if str(r.get("cd_acctit")) == OLD]
        print(f"== {dt} {no}: 분개 {len([r for r in low if r.get('no_acct')])}줄 " +
              ", ".join(f"{'차' if r['ty_gubn'] == '3' else '대'} {r['cd_acctit']} {r['nm_acctit']} {d(r.get('mn_bungae1') or r.get('mn_bungae2'))}" for r in low if r.get("no_acct")))
        if len(idx) != 1:
            print(f"  20600 줄 {len(idx)}개 — 이 전표는 안 고침"); continue
        print(f"  고칠 줄: {idx[0]}번 20600 의료기기 → {new} {nm}")
        if apply:
            W.edit(sa, idx[0], "cd_acctit", OLD, new3)
            got = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({idx[0]})")
            if str(got.get("cd_acctit")) != new:
                raise SystemExit(f"계정 칸이 {got.get('cd_acctit')} {got.get('nm_acctit')} — 멈춤")
            sa.keyboard.press("ArrowUp"); sa.wait_for_timeout(2500)   # 다른 줄로 옮겨 확정
            low = open_entry(sa, m, dt, no)   # 재조회
            now = [r for r in low if str(r.get("sq_bungae")) == str(got.get("sq_bungae"))]
            ok = len(now) == 1 and str(now[0].get("cd_acctit")) == new and not [r for r in low if str(r.get("cd_acctit")) == OLD]
            print(f"  재조회: {'저장됨' if ok else '★저장 안 됨'} ({now[0].get('cd_acctit') if now else '-'})")
            if not ok:
                raise SystemExit("저장 확인 실패 — 멈춤")
        sa.wait_for_timeout(2500)
    print("끝", "(실제 수정)" if apply else "(미리보기)")
