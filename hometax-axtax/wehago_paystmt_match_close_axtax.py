# -*- coding: utf-8 -*-
"""명령: "지급명세서 대조 마감" (2026-12-22 사용자 지정, 화면지도 섹션 63)
'2026귀속 연말정산 및 지급명세서.xlsx' 에서 12월 칸이 적힌 구역만:
  사업   → 사업소득지급명세서(연간집계표) SWBU0111 연간 합계(grp_2) 와 엑셀 '합계' 줄 금액·소득세·주민세가 같으면 마감
  기타ㆍ법인원천ㆍ이자ㆍ배당 → 기타소득지급명세서(연간집계표) SWET0108(거주자) + 이자배당원천징수영수증 SWET0105 합이 같으면 둘 다 마감
  퇴직   → 퇴직소득원천징수영수증 SWRE0105 tot_data 인원·소득세·주민세가 같으면 마감 (이 화면엔 지급액 합계가 없음)
  근로   → 급여자료입력 2026년 12월 귀속(지급일 전부 합) 과세·비과세·소득세·주민세·인원 을 엑셀 근로 12월 줄과 대조(2026-12-22 사용자 지정)
           → 같으면 연말정산 근로소득원천징수영수증 SWYM0101 '총괄' 탭 → 전사원불러오기, 다르거나 위하고 12월 귀속 없으면 안 함
마감 자체는 wehago_paystmt_close_axtax.do_period 그대로(위하고 12월 줄 있어야, 마감돼 있으면 해제 후 다시).
★다르면 마감하지 않고 결과.txt 에 엑셀값·위하고값을 적는다. 화면 출력에는 금액을 찍지 않는다.
★연말정산 화면은 인사연도(머리 배지)가 2026 이고 총괄 조회가 2026.01~ 일 때만. 총괄마감('마감해제' 버튼)이면 안 함.
  전사원불러오기 창 글자에 삭제·초기화·덮어 가 있으면 취소하고 멈춤.
플레이모도클럽·정자점 시트는 제외(사용자 지정 2026-12-21).
사용: python -I wehago_paystmt_match_close_axtax.py --dry [--sheets 1 20] [--kinds 사업 기타 퇴직 근로]
      python -I wehago_paystmt_match_close_axtax.py --sheets 20      (실제)
"""
import sys, os, re, time, argparse, datetime
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import XLSX, norm, biz_of, alive_dialogs, close_alerts, read_wehago, compare, month_row
import wehago_paystmt_close_axtax as P
from wehago_paystmt_close_axtax import Fail, button

sys.stdout.reconfigure(encoding="utf-8")
Y = 2026
EXCLUDE = ("플레이모도",)
P.SCREENS["SWRE0105"] = ("menu_2", "퇴직소득원천징수영수증")
P.SCREENS["SWYM0101"] = ("menu_1", "연말정산 근로소득원천징수영수증")
KIND_SCREENS = {"사업": ["SWBU0111"], "기타": ["SWET0108", "SWET0105"], "퇴직": ["SWRE0105"], "근로": ["SWYM0101"]}
# 구역: (머리 '월' 줄 몇 번째, 인원 열, 금액 열들, 소득세 열, 주민세 열) — 2026-12-22 시트 구조 확인
BLOCKS = {"근로": (0, 3, [4], 7, 8), "퇴직": (1, 10, [11], 12, 13), "사업": (2, 3, [4, 5, 6], 7, 8), "기타": (2, 10, [11], 12, 13)}


def num(v):
    return round(v) if isinstance(v, (int, float)) else 0


def excel_kinds(ws):
    """{구역: {인원, 금액, 소득세, 주민세}} — 12월 줄에 0 아닌 숫자가 있는 구역만. 값은 '합계' 줄."""
    heads = [r for r in range(1, 70) if str(ws.cell(r, 2).value or "").strip() == "월"]
    out = {}
    for kind, (i, cp, cm, ci, ch) in BLOCKS.items():
        if len(heads) <= i:
            continue
        h = heads[i]
        r12 = [r for r in range(h + 1, h + 19) if ws.cell(r, 2).value == 12]
        tot = [r for r in range(h + 1, h + 19) if str(ws.cell(r, 2).value or "").strip() == "합계"]
        if len(r12) != 1 or len(tot) != 1:
            continue
        if not any(num(ws.cell(r12[0], c).value) for c in [cp] + cm):
            continue
        t = tot[0]
        out[kind] = {"인원": num(ws.cell(t, cp).value), "금액": next((num(ws.cell(t, c).value) for c in cm if num(ws.cell(t, c).value)), 0),
                     "소득세": num(ws.cell(t, ci).value), "주민세": num(ws.cell(t, ch).value)}
    return out


def last_json(sa, part):
    for r in reversed(sa._got):
        if part in r.url:
            try:
                return r.json()
            except Exception:
                pass
    raise Fail(f"응답 없음 ({part})")


def wehago_total(sa, scr):
    """연간(1~12) 조회 → {인원, 금액, 소득세, 주민세} (2026-12-22 응답 확인)."""
    if scr == "SWRE0105":
        sa._got.clear()
        why = P.set_period(sa, 1, 12)
        if why:
            raise Fail(why)
        sa.wait_for_timeout(1500); close_alerts(sa)
        sa._got.clear(); button(sa, "조회").first.click(); sa.wait_for_timeout(3000); close_alerts(sa)
        g = (last_json(sa, "/swre0105/main/").get("tot_data") or [{}])[0]
        return {"인원": num(g.get("cnt")), "금액": None, "소득세": num(g.get("incomtax")), "주민세": num(g.get("resitax"))}
    P.query_rows(sa, scr, 1, 12)
    j = last_json(sa, P.QUERY[scr][0])
    if scr == "SWET0105":
        g = (j.get("sum") or [{}])[0]
        return {"인원": num(g.get("sum_etemp")), "금액": num(g.get("sum_pay")), "소득세": num(g.get("sum_income")), "주민세": num(g.get("sum_inhabit"))}
    g = j.get("grp_2") or {}
    g = g[0] if isinstance(g, list) and g else (g if isinstance(g, dict) else {})
    return {"인원": num(g.get("cnt_buemp", g.get("cnt_etemp"))), "금액": num(g.get("am_pay")),
            "소득세": num(g.get("am_income")), "주민세": num(g.get("am_inhabit"))}


def same(ex, wh):
    """인원은 엑셀이 월별 합이라 다를 수 있어 퇴직만 본다. 금액이 None(퇴직)이면 금액 빼고."""
    keys = ["소득세", "주민세"] + (["금액"] if wh["금액"] is not None else ["인원"])
    return [k for k in keys if ex[k] != wh[k]]


def close_retire(sa, dry, log, shot):
    """퇴직 마감 — ★2026-12-22 아직 실제로 안 눌러 봄. 창은 확인만 누르고 버튼이 '마감해제'로 바뀌어야 성공."""
    if P.is_closed(sa):
        return "이미 마감됨 → 그대로 둠"
    if dry:
        return "마감 예정"
    sa.screenshot(path=shot("마감전"))
    button(sa, "마감").click(); sa.wait_for_timeout(1000)
    log(f"    마감 창: {P.press_confirm(sa)}")
    try:
        log(f"    완료 창: {P.press_confirm(sa, timeout=5)}")
    except Fail:
        pass
    sa.wait_for_timeout(1500); sa.screenshot(path=shot("마감후"))
    if not P.is_closed(sa):
        raise Fail("마감 눌렀는데 버튼이 '마감해제'로 안 바뀜")
    return "마감 완료"


def load_all(sa, dry, log, shot):
    """연말정산 근로소득원천징수영수증 총괄 탭 → 전사원불러오기."""
    years = [t.strip() for t in sa.get_by_role("button", name=re.compile(r"^\s*20\d\d\s*$")).locator("visible=true").all_inner_texts()]
    if years != [str(Y)]:   # 한미식품은 2025 로 열려 2025귀속 총괄마감 화면이었음 (2026-12-22)
        raise Fail(f"머리 배지 연도가 {years} — {Y} 가 아님, 사람이 바꿔야 함")
    sa._got.clear()
    button(sa, "총괄").first.click(); sa.wait_for_timeout(3500)
    s = last_json(sa, "/swym0101/emplist/summary/")
    u = next(r.url for r in reversed(sa._got) if "/swym0101/emplist/summary/" in r.url)
    if "fg_yyend=0&" not in u or f"ym_settle_start={Y}01&" not in u:
        raise Fail("총괄 탭 조회가 아님 (정산년월 확인)")
    before = s.get("total_cnt") or 0
    if button(sa, "마감해제").count():
        return f"총괄마감 상태(사원 {before}명) → 안 함"
    if dry:
        return f"지금 사원 {before}명 → 전사원불러오기 예정"
    sa._got.clear()
    button(sa, "전사원불러오기").click(); sa.wait_for_timeout(1500)
    for _ in range(3):   # 확인 창이 몇 개 뜰지 모름 — 글자 보고 하나씩
        ds = alive_dialogs(sa)
        if not ds:
            break
        t = ds[-1].inner_text().strip()
        log(f"    창: {t.splitlines()[0][:70]}")
        if re.search(r"삭제|초기화|덮어", t):
            ds[-1].get_by_role("button", name="취소").first.click()
            raise Fail(f"지우는 창이라 취소함: {t.splitlines()[0][:50]}")
        P.press_confirm(sa); sa.wait_for_timeout(2500)
    sa.wait_for_timeout(2000)
    sa._got.clear(); button(sa, "조회").first.click(); sa.wait_for_timeout(3500)
    after = (last_json(sa, "/swym0101/emplist/summary/").get("total_cnt") or 0)
    sa.screenshot(path=shot("불러온뒤"))
    if not after:
        raise Fail("불러온 뒤에도 사원 0명")
    return f"전사원불러오기 완료 — 사원 {before}명 → {after}명"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--sheets", type=int, nargs="*", default=[])
    ap.add_argument("--kinds", nargs="*", default=list(KIND_SCREENS))
    a = ap.parse_args()
    t0 = time.time()
    roster = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or "")))
              for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    wbf = openpyxl.load_workbook(XLSX)   # 근로 대조: 수식 칸(합계 등) 구분용
    outdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "지급명세서대조",
                          f"{'dry_' if a.dry else ''}{datetime.datetime.now():%m%d_%H%M}")
    os.makedirs(outdir, exist_ok=True)
    logf = open(os.path.join(outdir, "결과.txt"), "w", encoding="utf-8")

    def log(s, money=None):   # 금액은 파일에만
        print(s, flush=True); logf.write(s + (f"  {money}" if money else "") + "\n"); logf.flush()

    log(f"{'[dry — 마감·불러오기 안 함]' if a.dry else '[실제]'} {datetime.datetime.now():%Y-%m-%d %H:%M}  구역 {a.kinds}")
    todo = []
    for k, ws in enumerate(wb.worksheets, 1):
        if (a.sheets and k not in a.sheets) or ws.title in ("양식", "Sheet13") or not norm(ws.cell(3, 3).value):
            continue
        if any(x in ws.title or x in str(ws.cell(3, 3).value) for x in EXCLUDE):
            log(f"[시트 {k}] {ws.title}: 제외 (플레이모도)"); continue
        kinds = {kd: v for kd, v in excel_kinds(ws).items() if kd in a.kinds}
        if kinds:
            todo.append((k, ws, kinds))
    log(f"대상 {len(todo)}곳 (12월 적힌 구역만): " + ", ".join(f"{k}:{'/'.join(v)}" for k, _, v in todo))
    cnt = {"마감": 0, "다름": 0, "불러옴": 0, "멈춤": 0}
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        main_pg = mains[0]
        for k, ws, kinds in todo:
            log(f"[시트 {k}] {ws.title}")
            biz, _ = biz_of(ws, roster)
            want = norm(ws.cell(3, 3).value)
            sa = None
            try:
                for kind, ex in kinds.items():
                    shot = lambda tag, kind=kind: os.path.join(outdir, f"{k:02d}_{kind}_{tag}.png")
                    try:
                        if kind == "근로":   # 12월 귀속이 위하고에 반영됐는지 먼저 (급여자료입력, 자기 탭을 열고 닫음)
                            r12 = month_row(ws, 12)
                            if not r12:
                                raise Fail("엑셀 근로 12월 줄을 못 찾음")
                            try:
                                w, why = read_wehago(c, main_pg, biz, want, Y, 12, outdir, f"{k:02d}_근로", basis="귀속")
                            except Exception as e:   # 41번(2026-12-22): 지급일 2027-01 → '작업년도 보다 이후의 년도입니다. 적용하시겠습니까?' 창이 막음, 누르지 않음
                                w, why = None, f"읽다 막힘 — 지급일이 다음 해면 '작업년도 이후' 창, 사람 확인 ({str(e).splitlines()[0][:40]})"
                            if not w:
                                cnt["다름"] += 1
                                log(f"  근로: 위하고 12월 귀속 못 읽음/없음({why}) → 불러오기 안 함"); continue
                            cmp = compare(ws, wbf.worksheets[k - 1], r12, w)
                            bad = [x for x in cmp if x[4] not in ("same", "formula", "skip")]
                            if bad:
                                cnt["다름"] += 1
                                log(f"  근로: 12월 귀속 다름({','.join(x[1] for x in bad)}) → 불러오기 안 함",
                                    f"엑셀↔위하고 {[(x[1], x[2], x[3]) for x in cmp]}"); continue
                            log(f"  근로: 12월 귀속 엑셀=위하고 일치 (지급일 {w['지급일수']}개)", f"{[(x[1], x[2], x[3]) for x in cmp]}")
                        whs = {}
                        for scr in KIND_SCREENS[kind]:
                            if sa:
                                why = P.go_screen(sa, scr, back=True)
                                if why:
                                    sa.close(); sa = None
                            if not sa:
                                main_pg.bring_to_front()
                                sa, why = P.open_company(c, main_pg, biz, want, scr)
                                if not sa:
                                    raise Fail(f"회사 열기 실패: {why}")
                                sa._got = []
                                sa.on("response", lambda r, sa=sa: sa._got.append(r) if "/smarta/" in r.url else None)
                            if kind == "근로":
                                res = load_all(sa, a.dry, log, shot)
                                cnt["불러옴"] += "완료" in res
                                log(f"  근로: {res}"); break
                            whs[scr] = wehago_total(sa, scr)
                            if kind != "기타" or scr == "SWET0105":
                                tot = {f: (None if any(w[f] is None for w in whs.values()) else sum(w[f] for w in whs.values())) for f in ex}
                                diff = same(ex, tot)
                                if diff:
                                    cnt["다름"] += 1
                                    log(f"  {kind}: 다름({','.join(diff)}) → 마감 안 함", f"엑셀 {ex} / 위하고 {whs}"); break
                                log(f"  {kind}: 엑셀=위하고 일치", f"{ex}")
                                for s2 in KIND_SCREENS[kind]:   # 같으면 그 구역 화면 마감
                                    if s2.lower() not in sa.url.lower():
                                        why = P.go_screen(sa, s2, back=True)
                                        if why:
                                            raise Fail(f"{s2} 다시 열기 실패: {why}")
                                    r2 = close_retire(sa, a.dry, log, shot) if s2 == "SWRE0105" else P.do_period(sa, s2, a.dry, log, shot)
                                    cnt["마감"] += "마감 완료" in r2
                                    log(f"    {P.SCREENS[s2][1]}: {r2}")
                    except Fail as e:
                        cnt["멈춤"] += 1
                        log(f"  {kind}: 멈춤 — {e}")
                        if sa:
                            sa.screenshot(path=shot("멈춤")); sa.close(); sa = None
                    time.sleep(2)
            except Exception as e:
                cnt["멈춤"] += 1
                log(f"  멈춤 — 예상 못 한 오류 {str(e).splitlines()[0][:80]}")
            finally:
                if sa:
                    sa.close()
    log(f"끝 — 마감 {cnt['마감']} · 다름 {cnt['다름']} · 전사원불러오기 {cnt['불러옴']} · 멈춤 {cnt['멈춤']}")
    log(f"[시간] {int(time.time() - t0) // 60}분 {int(time.time() - t0) % 60}초  결과 폴더 {outdir}")


if __name__ == "__main__":
    main()
