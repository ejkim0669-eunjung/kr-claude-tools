"""위하고 퇴직급여추계액명세서(SWRE0104) 계산·저장 — 명령 "퇴직급여 추계액" (2026-12-14, 아이러브안과로 확인).

  python -I wehago_retire_esti_axtax.py --firm 아이러브안과 --ym 2026-12
  python -I wehago_retire_esti_axtax.py --firm 아이러브안과 --ym 2026-12 --fix 103:8454206:2820000

- 기본: 조회 → "기존 데이터를 불러오시겠습니까?" 에 '취소' = 저장값 버리고 급여자료로 새로 계산(새 달 급여 반영).
  --keep 이면 '확인'(저장값 유지, 다시 보기만).
- --fix 코드:최근3개월급여총액:년간상여총액 — 육아휴직자 등 손으로 고칠 줄. 칸에 넣고 Enter 하면 바로 PUT 저장됨.
  육아휴직자 = 휴직 전 3개월 기본급+식대(일할) / 휴직 전 12개월 상여 (화면지도 섹션 52, debug_explore\\퇴직추계\\recalc_103.py).
  ★새로 계산('취소')하면 --fix 값도 지워지므로 매번 같이 넘긴다.
- 끝에 다시 조회('확인') → 응답 줄로 줄별 추계액 합 = 합계 검산, --fix 줄 값 확인, 캡처 2장(debug_explore\\퇴직추계\\).
- 금액은 화면에 자릿수만 찍는다. 로그인은 사람.
"""
import os, sys, re, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login, wehago_main, Laps, Fail

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "퇴직추계")
MENU = "SWRE0104"
COL_X = {"3개월": 972, "상여": 1137}      # 캡처(1920폭) 기준 칸 가운데 x
ROW0_Y, ROW_H, VIS = 340, 35, 15          # 첫 줄 y, 줄 높이, 한 화면 줄 수(빈 줄 포함) — 캡처 px


def open_firm(ctx, main, firm):
    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(firm); box.press("Enter"); main.wait_for_timeout(3000)
    btns = main.locator("button.btn_quick:visible", has_text="급여")
    keep = [i for i in range(btns.count())
            if "사용안함" not in btns.nth(i).locator("xpath=ancestor::li[1] | ancestor::tr[1]").first.inner_text()]
    if len(keep) != 1:
        raise Fail(f"'{firm}' 본 회사 {len(keep)}곳 — 1곳이어야 함")
    with ctx.expect_page(timeout=20000) as np:
        btns.nth(keep[0]).click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa):
        raise SystemExit("SmartA 로그인 화면 — 사람이 로그인")
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(800)
    link = sa.locator(f"a#{MENU}")
    if not link.filter(visible=True).count():
        sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1200)
    link.filter(visible=True).first.click(); sa.wait_for_timeout(6000)
    if MENU not in sa.url:
        raise Fail("퇴직급여추계액명세서로 못 옮김")
    return sa


def pick_month(sa, ym):
    y, m = ym.split("-")
    sa.locator(".icon_datefield:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
    if sa.locator("strong:visible, span:visible, div:visible", has_text=re.compile(rf"^{y}$")).count() == 0:
        raise Fail(f"달력 연도가 {y} 아님 — 위하고 기수 확인")
    sa.get_by_text(f"{int(m)}월", exact=True).filter(visible=True).first.click(); sa.wait_for_timeout(800)


def find_rows(o):
    if isinstance(o, list) and o and isinstance(o[0], dict) and "am_retireesti" in o[0]:
        return o
    if isinstance(o, dict):
        for v in o.values():
            r = find_rows(v)
            if r:
                return r
    return None


def query(sa, answer):
    """조회 → 확인창이 뜨면 answer('취소'=새로 계산 / '확인'=저장값). 응답에서 줄 목록 반환."""
    got = []
    h = lambda r: got.append(r) if "swre0104/search" in r.url.lower() else None
    sa.on("response", h)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(2500)
    if sa.get_by_text("기존데이터를 불러오시겠습니까", exact=False).filter(visible=True).count():
        b = sa.get_by_role("button", name=answer, exact=True).filter(visible=True)
        if b.count() != 1:
            raise Fail(f"'{answer}' 버튼 {b.count()}개")
        b.first.click()
    sa.wait_for_timeout(5000)
    sa.remove_listener("response", h)
    rows = None
    for r in got:
        try:
            rows = find_rows(r.json()) or rows
        except Exception:
            pass
    if is_login(sa):
        raise SystemExit("로그인 화면 — 중단")
    return rows


def fix_row(sa, rows, code, three, bonus, dpr):
    idx = [str(x.get("cd_emp")) for x in rows].index(code)
    n = len(rows)
    top = max(0, n + 1 - VIS)
    sa.mouse.move(960 / dpr, 600 / dpr); sa.mouse.wheel(0, 3000 if top else 0); sa.wait_for_timeout(1000)
    y = (ROW0_Y + (idx - top) * ROW_H) / dpr
    puts = []
    h = lambda r: puts.append(r.post_data or "") if r.method == "PUT" and "swre0104" in r.url else None
    sa.on("request", h)
    for col, val in (("3개월", three), ("상여", bonus)):
        sa.mouse.click(COL_X[col] / dpr, y); sa.wait_for_timeout(600)
        sa.keyboard.type(str(val), delay=60); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
        emp = re.findall(r"cd_emp=(\w+)", puts[-1] if puts else "")
        if emp != [code]:
            raise Fail(f"{code} 줄이 아닌 {emp} 에 저장됨 — 멈춤 (--fix 없이 다시 돌리면 새로 계산돼 원래대로)")
    sa.remove_listener("request", h)
    print(f"  {code} 두 칸 저장")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", required=True)
    ap.add_argument("--ym", required=True, help="기준년월 YYYY-MM (보통 12월)")
    ap.add_argument("--fix", action="append", default=[], help="코드:최근3개월급여총액:년간상여총액")
    ap.add_argument("--keep", action="store_true", help="새로 계산하지 않고 저장값만 다시 봄")
    a = ap.parse_args()
    fixes = [f.split(":") for f in a.fix]
    assert all(len(f) == 3 and f[1].isdigit() and f[2].isdigit() for f in fixes), "--fix 모양: 코드:숫자:숫자"
    t = Laps()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_ = wehago_main(ctx)
        sa = open_firm(ctx, main_, a.firm)
        try:
            dpr = sa.evaluate("devicePixelRatio")
            pick_month(sa, a.ym); t.lap("열기")
            rows = query(sa, "확인" if a.keep else "취소")
            if not rows:
                raise Fail("조회 응답에서 줄을 못 읽음 — 멈춤")
            for code, three, bonus in fixes:
                fix_row(sa, rows, code, three, bonus, dpr)
            t.lap("계산·고침")
            rows = query(sa, "확인")
            tot = sum(int(float(x.get("am_retireesti") or 0)) for x in rows)
            for code, three, bonus in fixes:
                x = [r for r in rows if str(r.get("cd_emp")) == code][0]
                ok = int(float(x["am_paysum"])) == int(three) and int(float(x["am_allowsum"])) == int(bonus)
                print(f"  {code} 저장값 {'맞음' if ok else '★다름'} · 추계액 {len(str(int(float(x['am_retireesti']))))}자리")
            print(f"[결과] {a.firm} {a.ym} 인원 {len(rows)}명 · 추계액 합계 {len(str(tot))}자리 (줄별 합)")
            os.makedirs(OUT, exist_ok=True)
            sa.screenshot(path=os.path.join(OUT, f"{a.firm}_퇴직급여추계액_{a.ym}_위.png"))
            sa.mouse.move(960 / dpr, 600 / dpr); sa.mouse.wheel(0, 3000); sa.wait_for_timeout(1000)
            sa.screenshot(path=os.path.join(OUT, f"{a.firm}_퇴직급여추계액_{a.ym}_아래.png"))
            print(f"  캡처 {OUT}\\{a.firm}_퇴직급여추계액_{a.ym}_위/아래.png — 합계줄과 눈으로 대조")
            t.lap("검산·캡처")
        finally:
            sa.close()
    print(t)
    print("[개선점] 합계줄 글자는 canvas 라 못 읽음 — 줄별 합을 캡처 합계줄과 사람이 대조")


if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        raise SystemExit(f"멈춤: {e}")
