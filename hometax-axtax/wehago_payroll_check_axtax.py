# -*- coding: utf-8 -*-
"""원천세 신고전 점검 — 위하고 SmartA 급여자료입력(SWSA0101)에서 귀속월 '지급일자' 목록이 있는지 거래처별로 본다.

준비: 9333 크롬(chrome-profile)에서 위하고에 사람이 로그인, 메인(wehago.com/#/main) 탭 1개.
사용:  python -I wehago_payroll_check_axtax.py 2026-11              명단의 원천신고대상(매월·반기) 전체
       python -I wehago_payroll_check_axtax.py 2026-10 --rows 1 2   명단 1·2번째 줄만
판정:  지급일자 목록에 줄이 있으면 '입력있음', '데이터가 없습니다'면 '미입력'. 그 밖은 '확인필요'.
저장:  바탕 화면\\원천세 점검\\{YYYY-MM}\\ 결과.html + 거래처별 지급일자 창 캡처(png). 채팅/콘솔엔 상호·금액을 찍지 않는다.
순서는 2026-11-30 실제로 열어 확인한 것 (화면지도.md 섹션 10). 아무것도 저장·변경하지 않는다 — Esc 는 '추가입력' 이라 쓰지 않는다.
"""
import sys, os, re, time, argparse, datetime, html
import openpyxl
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
CDP = "http://127.0.0.1:9333"
LIST = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
SAVE_BASE = r"C:\Users\admin\Desktop\원천세 점검"
TARGET = {"매월 당월", "반기 당월", "반기 익월"}  # L열 원천신고대상 (사용자 지정: 매월+반기)
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"


def load_targets(rows):
    ws = openpyxl.load_workbook(LIST, data_only=True, read_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        if str(r[11] or "").strip() not in TARGET or (rows and i not in rows):
            continue
        out.append((i, str(r[2] or "").strip(), re.sub(r"\D", "", str(r[3] or ""))))
    return out


def is_login(pg):
    return pg.locator("input[type=password]").count() > 0


def close_popups(sa):
    """급여자료입력을 열면 뜨는 창들을 '바꾸지 않는 쪽'으로만 닫는다. 모르는 창이면 문구를 돌려주고 멈춘다."""
    for _ in range(8):
        sa.wait_for_timeout(1500)
        d = sa.locator(DLG)
        if not d.count():
            return None
        top = d.last
        text = top.inner_text()
        if "변경하시겠습니까" in text or "취소하십시오" in text:      # ① 제출비과세 변경 / ④ 비과세 미설정 확인
            top.get_by_role("button", name="취소", exact=True).click()
        elif "장기요양보험료 산정 방식" in text:                       # ② 안내문 (체크칸은 건드리지 않음)
            top.get_by_role("button", name="확인", exact=True).click()
        elif "코드참고사항" in text:                                   # ③ 수당 및 공제등록 → X
            top.locator("span.WSC_LUXSpriteIcon:visible").first.click()
        else:
            return text.strip().splitlines()[0][:40] if text.strip() else "(글자 없는 창)"
    return "창이 계속 뜸"


def run_one(c, main, idx, name, biz, y, m, outdir):
    if len(biz) != 10:
        return idx, name, "건너뜀", "사업자번호 없음 — 직접 확인"
    if is_login(main):
        raise SystemExit("위하고 로그인 화면 — 중단 (사람이 로그인)")

    box = main.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))   # 문구 끝이 바뀜(2026-12-15)
    box.fill(biz); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="급여")
    if btn.count() != 1:
        return idx, name, "건너뜀", f"검색 결과 '급여' 버튼 {btn.count()}개"

    with c.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value
    try:
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if is_login(sa):
            raise SystemExit("SmartA 로그인 화면 — 중단")
        promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
        if promo.count():
            promo.first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#menu_1").click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSA0101.text_link").click(); sa.wait_for_timeout(5000)
        bad = close_popups(sa)
        if bad:
            return idx, name, "확인필요", f"모르는 창: {bad}"

        # 귀속연월: 달력에서 m월 → 화면 값으로 검증 (연도는 기본값 — 다르면 확인필요)
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        mb = sa.locator("td.date_day button:visible", has_text=re.compile(rf"^{m}월$"))
        if mb.count() != 1:
            return idx, name, "확인필요", f"달력 {m}월 버튼 {mb.count()}개"
        mb.click(); sa.wait_for_timeout(2500)
        bad = close_popups(sa)
        if bad:
            return idx, name, "확인필요", f"모르는 창: {bad}"
        ym = sa.locator("span.fakeinput:visible").first.inner_text().strip()
        if ym != f"{y}.{m:02d}":
            return idx, name, "확인필요", f"귀속연월이 {ym} 로 보임"

        # 지급일 코드도움 → '지급일자' 창
        helpers = sa.locator("div.fakebutton:visible", has_text="코드도움열기")
        if helpers.count() != 1:
            return idx, name, "확인필요", f"코드도움 버튼 {helpers.count()}개"
        helpers.click(); sa.wait_for_timeout(2500)
        d = sa.locator(DLG).filter(has_text="지급일자").filter(has_text="추가입력")
        if d.count() != 1:
            return idx, name, "확인필요", "지급일자 창이 안 열림"
        shot = os.path.join(outdir, f"지급일자_{idx:03d}_{name}.png")
        sa.screenshot(path=shot)
        empty = d.get_by_text("데이터가 없습니다").locator("visible=true").count() > 0
        x = d.locator("span.WSC_LUXSpriteIcon:visible")
        if x.count() == 1:
            x.click(); sa.wait_for_timeout(1000)
        return idx, name, ("미입력" if empty else "입력있음"), os.path.basename(shot)
    finally:
        sa.close()


def write_html(path, y, m, rows):
    order = {"미입력": 0, "확인필요": 1, "건너뜀": 2, "입력있음": 3}
    tr = "".join(f"<tr class='{html.escape(s)}'><td>{i}</td><td>{html.escape(n)}</td><td>{html.escape(s)}</td><td>{html.escape(note)}</td></tr>"
                 for i, n, s, note in sorted(rows, key=lambda r: (order.get(r[2], 9), r[0])))
    cnt = {k: sum(r[2] == k for r in rows) for k in order}
    with open(path, "w", encoding="utf-8") as f:
        f.write(f"""<!doctype html><meta charset="utf-8"><title>원천세 점검 {y}-{m:02d}</title>
<style>body{{font-family:sans-serif;margin:16px}}td,th{{border:1px solid #ccc;padding:4px 8px}}table{{border-collapse:collapse}}
.미입력{{background:#fdd}}.확인필요,.건너뜀{{background:#ffd}}</style>
<h2>원천세 신고전 점검 — {y}년 {m}월 귀속 급여자료입력 (지급일자 목록 기준)</h2>
<p>{' / '.join(f'{k} {v}' for k, v in cnt.items())} — 만든 시각 {datetime.datetime.now():%Y-%m-%d %H:%M}</p>
<table><tr><th>명단</th><th>상호</th><th>결과</th><th>비고(캡처 파일)</th></tr>{tr}</table>""")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym", help="YYYY-MM (귀속연월)")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    a = ap.parse_args()
    y, m = map(int, a.ym.split("-"))
    targets = load_targets(set(a.rows))
    outdir = os.path.join(SAVE_BASE, f"{y}-{m:02d}")
    os.makedirs(outdir, exist_ok=True)
    print(f"대상 {len(targets)}곳 / {y}년 {m}월 귀속")
    rows = []
    path = os.path.join(outdir, f"원천세점검_{y}-{m:02d}.html")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main = mains[0]
        main.bring_to_front()
        try:
            for idx, name, biz in targets:
                try:
                    r = run_one(c, main, idx, name, biz, y, m, outdir)
                except SystemExit:
                    raise
                except Exception as e:
                    r = (idx, name, "확인필요", "오류: " + str(e).splitlines()[0][:80])
                rows.append(r)
                print(f"[명단 {r[0]}번] {r[2]}" + ("" if r[2] in ("입력있음", "미입력") else f" — {r[3] if not r[3].endswith('.png') else ''}"), flush=True)
                write_html(path, y, m, rows)  # 중간에 끊겨도(한도·로그아웃) 여기까지는 남도록 거래처마다 저장
                time.sleep(3)  # 연속 조회 사이 쉼
        finally:
            write_html(path, y, m, rows)
            print("결과 저장:", path)


if __name__ == "__main__":
    main()
