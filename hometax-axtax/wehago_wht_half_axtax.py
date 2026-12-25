# -*- coding: utf-8 -*-
"""원천징수이행상황신고서(SWTA0101) 반기(여러 달) 작성 — 귀속·지급 기간 같은 범위(예: 7~12월).
사용: python -I wehago_wht_half_axtax.py --firm 큐플러스매니지먼트 --from 7 --to 12 [--xlsx 연말정산지급명세.xlsx] [--apply]
  기본 = 미리보기(저장본 있으면 저장본, 없으면 새 계산을 읽기만).
  --apply = 저장본 없으면 '저장', 있으면 손 조정 없을 때만 [취소] 새로불러오기(=다시 계산·저장, 화면지도 27).
            그 뒤 다른 화면 갔다 와서 [확인] 저장본 = 새 계산인지 재검사.
  --xlsx 를 주면 A01 소득세 ↔ 엑셀 근로소득 소득세 칸 합(그 달들) 대조(금액은 자릿수만 출력).
  --close = ★마감(--apply 로 작성·대조가 끝난 저장본만, 새 계산 안 함). 마감 뒤 다시 조회해 yn_close=2·줄 값 그대로 확인.
전자신고·제출은 하지 않는다."""
import sys, os, re, json, argparse
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # python -I 는 스크립트 폴더를 안 넣음
from axtax_common import CDP, WORK, wehago_main, open_smarta
from wehago_payroll_check_axtax import DLG
from dohwa_payroll_check_axtax import wht_rows
from dohwa_payroll_wehago_axtax import manual_adjust

Y = 2026
PERIOD_JS = """() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();
    return b.top>170&&b.top<210&&b.width>0}).map(e=>[e.innerText.trim(), e.getBoundingClientRect().left])"""


def dlg(sa):
    return [t.strip().replace("\n", " / ")[:150] for t in sa.locator(DLG).all_inner_texts()]


def set_period(sa, m1, m2):
    """기간 4칸 = [년,월]×4 (귀속 시작·끝, 지급 시작·끝). 시작을 고르면 끝이 따라오므로 시작 → 끝 순서.
    좌표 공식은 wehago_interest_wht_axtax.wht_period 와 같음(화살표 left+33,189 / 항목 left+6, 201.6+24×(월-0.5))."""
    want = [str(Y), f"{m1:02d}", str(Y), f"{m2:02d}"] * 2
    for k, m in ((1, m1), (3, m2), (5, m1), (7, m2)):
        v = sa.evaluate(PERIOD_JS)
        if len(v) != 8:
            raise SystemExit(f"기간 칸 {len(v)}개 — 화면 확인 필요")
        if v[k][0] == f"{m:02d}":
            continue
        sa.mouse.click(v[k][1] + 33, 189); sa.wait_for_timeout(1000)
        sa.mouse.click(v[k][1] + 6, 201.6 + 24 * (m - 0.5)); sa.wait_for_timeout(800)
    got = [x[0] for x in sa.evaluate(PERIOD_JS)]
    if got != want:
        raise SystemExit(f"기간이 안 맞음: {got} (원하는 값 {want})")


def query(sa, m1, m2, button):
    """조회 → 저장본 창이 뜨면 button('확인'=저장본, '취소'=새로불러오기). (json, 저장본있었나)"""
    set_period(sa, m1, m2)
    got = []
    h = lambda r: got.append(r) if r.url.split("?")[0].rstrip("/").endswith("swta0101") else None
    sa.on("response", h)
    try:
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3500)
        d = sa.locator(DLG).filter(has_text="저장된 데이터를 불러오시겠습니까")
        saved = d.count() == 1
        if saved:
            got.clear()
            d.get_by_role("button", name=button, exact=True).click(); sa.wait_for_timeout(4000)
    finally:
        sa.remove_listener("response", h)
    if not got:
        raise SystemExit(f"신고서 조회 응답 없음 / 창: {dlg(sa)}")
    rest = dlg(sa)
    if rest:
        raise SystemExit(f"조회 뒤 남은 창: {rest}")
    return got[-1].json(), saved


def nav(sa, scr):
    """메뉴 화면으로 '뒤로' → menu_3(원천) 묶음 → 화면."""
    sa.go_back(); sa.wait_for_timeout(2500)
    sa.locator("a#menu_3").click(); sa.wait_for_timeout(1200)
    sa.locator(f"a#{scr}.text_link").click(); sa.wait_for_timeout(4500)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()


def excel_tax(path, m1, m2):
    """엑셀 첫 시트 근로소득 소득세 칸(G열) 합, 그 달 줄들 (wehago_paystmt_sheet_axtax 와 같은 양식)."""
    import openpyxl
    from wehago_paystmt_sheet_axtax import month_row
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = [month_row(ws, m) for m in range(m1, m2 + 1)]
    if not all(rows):
        raise SystemExit(f"엑셀에서 월 줄 못 찾음: {rows}")
    return sum(int(ws.cell(r, 7).value or 0) for r in rows)


def show(tag, j):
    rows = wht_rows(j)
    hd = {k: v for k, v in (j.get("header") or {}).items() if not k.startswith("am") and v not in (None, "", 0)}
    print(f"[{tag}] 줄(코드: 인원) {{{', '.join(f'{k}: {v[0]}' for k, v in sorted(rows.items()))}}}")
    print(f"[{tag}] 머리 칸(금액 제외): {json.dumps(hd, ensure_ascii=False)[:600]}")
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", required=True)
    ap.add_argument("--from", dest="m1", type=int, required=True)
    ap.add_argument("--to", dest="m2", type=int, required=True)
    ap.add_argument("--xlsx")
    g = ap.add_mutually_exclusive_group(); g.add_argument("--apply", action="store_true"); g.add_argument("--close", action="store_true")
    a = ap.parse_args()
    out = os.path.join(WORK, "debug_explore", "신고서반기"); os.makedirs(out, exist_ok=True)
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main_pg = wehago_main(c)
        with open_smarta(c, main_pg, a.firm, quick="급여") as sa:
            for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
                b.click()
            sa.locator("a#menu_3").click(); sa.wait_for_timeout(1200)
            sa.locator("a#SWTA0101.text_link").click(); sa.wait_for_timeout(4500)
            for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
                b.click()
            j, saved = query(sa, a.m1, a.m2, "확인")
            json.dump(j, open(os.path.join(out, f"{a.firm}_{a.m1:02d}-{a.m2:02d}_처음.json"), "w", encoding="utf-8"), ensure_ascii=False)
            print(f"저장본: {'있음' if saved else '없음(새 계산 화면)'} / 마감: {(j.get('header') or {}).get('yn_close')}")
            rows = show("처음", j)
            if (j.get("header") or {}).get("yn_close") == "2":
                raise SystemExit("이미 마감된 신고서 — 건드리지 않음")
            if a.xlsx and "A01" in rows:
                xt, wt = excel_tax(a.xlsx, a.m1, a.m2), rows["A01"][2]
                print(f"A01 소득세 ↔ 엑셀 근로 소득세 합: {'같음' if xt == wt else '다름'} (위하고 {len(str(abs(wt)))}자리, 차이 {len(str(abs(wt - xt)))}자리)")
            if a.close:
                if not saved:
                    raise SystemExit("저장본 없음 — 먼저 --apply")
                sa.get_by_role("button", name="마감", exact=True).click(); sa.wait_for_timeout(2000)
                d = sa.locator(DLG).filter(has_text="원천징수 신고")
                if d.count() != 1:
                    raise SystemExit(f"마감 안내 창 이상: {dlg(sa)}")
                print("마감 창:", dlg(sa))
                try:
                    d.locator("button:visible", has_text=re.compile(r"^\s*확인(\s*\(enter\))?\s*$")).click(timeout=8000); sa.wait_for_timeout(4000)
                except Exception as e:   # 2026-12-23 대진메탈: 눌렸는데도 겹친 창 때문에 시간초과로 나옴 → 아래 재조회 yn_close 로 판정
                    print("확인 클릭 시간초과 — 재조회로 판정:", str(e).splitlines()[0][:60])
                print("뒤 창:", dlg(sa))
                nav(sa, "SWTA0101")
                j2, _ = query(sa, a.m1, a.m2, "확인")
                ok = (j2.get("header") or {}).get("yn_close") == "2" and wht_rows(j2) == rows
                print("마감 재조회:", "마감됨, 줄 값 그대로 (통과)" if ok else "이상 — 사람 확인")
                sys.exit(0 if ok else 1)
            if not a.apply:
                print("미리보기 끝 — 위하고에 쓴 것 없음"); return
            if saved:
                adj = manual_adjust(j)
                if adj:
                    raise SystemExit(f"저장본에 손 조정 칸 {adj[:6]} — 새로불러오기하면 지워지므로 멈춤(사람 확인)")
                nav(sa, "SWTA0101")
                j, _ = query(sa, a.m1, a.m2, "취소")      # 새로불러오기 = 다시 계산·저장(화면지도 27)
            else:
                sa.locator("button:visible", has_text="저장").first.click(); sa.wait_for_timeout(1500)
                d = sa.locator(DLG).filter(has_text="저장 하시겠습니까")
                if d.count() != 1:
                    raise SystemExit(f"저장 확인창 없음: {dlg(sa)}")
                d.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(3000)
                if dlg(sa):
                    raise SystemExit(f"저장 뒤 남은 창: {dlg(sa)}")
            new = show("작성", j)
            nav(sa, "SWTA0101")
            j2, saved2 = query(sa, a.m1, a.m2, "확인")
            json.dump(j2, open(os.path.join(out, f"{a.firm}_{a.m1:02d}-{a.m2:02d}_저장본.json"), "w", encoding="utf-8"), ensure_ascii=False)
            got = show("저장본 재확인", j2)
            ok = saved2 and got == new
            print("재검사:", "저장본 = 작성값 (통과)" if ok else f"다름/저장본 없음(saved={saved2}) — 사람 확인")
            if not ok:
                sys.exit(1)


if __name__ == "__main__":
    main()
