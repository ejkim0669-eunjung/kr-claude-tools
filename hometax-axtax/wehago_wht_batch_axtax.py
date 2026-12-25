# -*- coding: utf-8 -*-
"""원천징수이행상황신고서 여러 회사 반기 작성 (2026-12-23 사용자 "12월귀속 급여 반영된곳 신고서 작성").
대상 = '…지급명세서 수정.xlsx' 근로 12월 금액이 있는 시트 − 플레이모도 − 귀속/지급이 다른 회사(명단 '익월').
회사마다 SWTA0101 7~12월 조회(저장본 있으면 저장본) ↔ 엑셀 6개월 소득세(A01 간이·A02 중도·A03 일용·A20 퇴직·A30 사업·기타이자배당) 대조.
사용: python -I wehago_wht_batch_axtax.py [--sheets 3 5]            점검
★점검도 저장본이 없는 회사는 조회만으로 위하고에 저장본이 생긴다(2026-12-23 확인: 18·31·34번) — 완전한 '읽기만'이 아님.
      python -I wehago_wht_batch_axtax.py --apply [--sheets ...]    ★쓰기
--apply: 저장본 없음 → 새 계산이 엑셀과 같을 때만 저장 / 저장본이 엑셀과 다르고 손조정 없음 → 새로불러오기(전 값 json 보관) / 같으면 그대로 둠.
         마감본·손조정·기간이 7~12 아님·새 계산도 다름(새로 저장 안 함) 은 안 건드리고 이유만. 끝에 저장본 재조회. 마감은 안 함.
"""
import sys, os, re, json, time, argparse, datetime
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wehago_paystmt_sheet_axtax import XLSX, LIST, norm, biz_of, month_row
import wehago_paystmt_close_axtax as P
import wehago_wht_half_axtax as H
from dohwa_payroll_check_axtax import wht_rows
from dohwa_payroll_wehago_axtax import manual_adjust

sys.stdout.reconfigure(encoding="utf-8")
P.SCREENS["SWTA0101"] = ("menu_3", "원천징수이행상황신고서")
BOOK = XLSX.replace(".xlsx", " 수정.xlsx")   # 사용자 기준 파일
M1, M2 = 7, 12
OTHER = ("A40", "A50", "A60", "A80")   # 기타·이자·배당·법인원천 = 엑셀 한 구역


def excel_tax(ws):
    """엑셀 7~12월 소득세 합 {구역: 원}. '월' 머리 줄 3개 — 근로 G·중도 L / 일용 G·퇴직 L / 사업 G·기타 L."""
    heads = [r for r in range(1, 70) if str(ws.cell(r, 2).value or "").strip() == "월"]
    if len(heads) != 3:
        raise ValueError(f"'월' 머리 줄 {len(heads)}개")
    out = {}
    for (a, b), h, end in zip((("근로", "중도"), ("일용", "퇴직"), ("사업", "기타")), heads, heads[1:] + [70]):
        rs = [r for r in range(h + 1, end) if ws.cell(r, 2).value in range(M1, M2 + 1)]
        for name, col in ((a, 7), (b, 12)):
            vals = [ws.cell(r, col).value for r in rs]
            out[name] = round(sum(v for v in vals if isinstance(v, (int, float))))
    return out


def diffs(ex, rows):
    t = lambda *cs: sum(rows.get(c, (0, 0, 0))[2] for c in cs)
    wh = {"근로": t("A01"), "중도": t("A02"), "일용": t("A03"), "퇴직": t("A20"), "사업": t("A30"), "기타": t(*OTHER)}
    return {k: (ex[k], wh[k]) for k in ex if ex[k] != wh[k]}


def pay_ok(ws, rows):
    """A01 총지급이 엑셀 7~12월 과세(금액-비과세)와 금액·합계 사이인가 — 소득세 0원 회사의 빠진 달을 잡는다."""
    rs = [r for r in (month_row(ws, m) for m in range(M1, M2 + 1)) if r]
    s = lambda c: round(sum(v for r in rs if isinstance(v := ws.cell(r, c).value, (int, float))))
    d, e, f = s(4), s(5), s(6)
    return min(d - e, d, f) <= rows.get("A01", (0, 0, 0))[1] <= max(d, f)


def targets(only):
    rs = list(openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True))
    ros = [(norm(r[2]), re.sub(r"\D", "", str(r[3] or ""))) for r in rs]
    kind = {re.sub(r"\D", "", str(r[3] or "")): str(r[11] or "").strip() for r in rs}
    for k, w in enumerate(openpyxl.load_workbook(BOOK, data_only=True).worksheets, 1):
        if not w.cell(3, 3).value or (only and k not in only):
            continue
        r = month_row(w, 12)
        if not (r and w.cell(r, 3).value and w.cell(r, 6).value) or "플레이모도" in w.title:
            continue
        biz = biz_of(w, ros)[0]
        yield k, w, biz, norm(w.cell(3, 3).value), kind.get(biz, "명단에 없음")


def one(sa, ws, apply, tag, out):
    ex = excel_tax(ws)
    save = lambda j, t: json.dump(j, open(os.path.join(out, f"{tag}_{t}.json"), "w", encoding="utf-8"), ensure_ascii=False)
    j, saved = H.query(sa, M1, M2, "확인"); save(j, "처음")
    h = j.get("header") or {}
    if (h.get("ym_rvrsfrom"), h.get("ym_rvrsto"), h.get("ym_payfrom"), h.get("ym_payto")) != ("202607", "202612") * 2:
        return "확인필요", f"신고서 기간이 7~12월 아님 (귀속 {h.get('ym_rvrsfrom')}~{h.get('ym_rvrsto')} 지급 {h.get('ym_payfrom')}~{h.get('ym_payto')})"
    rows, adj = wht_rows(j), manual_adjust(j)
    d = diffs(ex, rows)
    if not pay_ok(ws, rows):
        d["근로 지급액"] = "다름"
    txt = "엑셀과 같음" if not d else "엑셀과 다름 " + str(sorted(d))
    info = f"반기구분 {h.get('fg_mmpart')}, 줄 {sorted(rows)}, {txt}" + (f", 손조정 {adj[:4]}" if adj else "")
    if h.get("yn_close") == "2":
        return ("마감됨" if not d else "확인필요"), "이미 마감 — 안 건드림, " + info
    if saved and not d:
        return "작성돼 있음", info
    if not apply:
        return ("새로불러오기 필요" if saved else "조회로 저장됨") if not (saved and adj) else "확인필요", info
    if saved:
        if adj:
            return "확인필요", "저장본에 손조정 — 안 건드림, " + info
        H.nav(sa, "SWTA0101"); j, _ = H.query(sa, M1, M2, "취소"); save(j, "새로불러옴")
    else:
        if d or adj:
            return "확인필요", "새 계산이 엑셀과 다름/조정 있음 — 저장 안 함, " + info
        sa.locator("button:visible", has_text="저장").first.click(); sa.wait_for_timeout(1500)
        q = sa.locator(H.DLG).filter(has_text="저장 하시겠습니까")
        if q.count() != 1:
            raise RuntimeError(f"저장 확인창 없음: {H.dlg(sa)}")
        q.get_by_role("button", name="확인", exact=True).click(); sa.wait_for_timeout(3000)
    new = wht_rows(j)
    H.nav(sa, "SWTA0101"); j2, saved2 = H.query(sa, M1, M2, "확인"); save(j2, "저장본")
    if not saved2 or wht_rows(j2) != new:
        return "확인필요", f"저장본 재확인 실패(저장본 {saved2})"
    d2 = diffs(ex, new)
    if not pay_ok(ws, new):
        d2["근로 지급액"] = "다름"
    chg = sorted(c for c in set(rows) | set(new) if rows.get(c) != new.get(c)) if saved else []
    return ("작성함" if not d2 else "확인필요"), f"{'새로불러옴, 바뀐 줄 ' + str(chg) if saved else '새로 저장'}, 저장본 재확인 같음, " + ("엑셀과 같음" if not d2 else "엑셀과 다름 " + str(sorted(d2)))


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--apply", action="store_true"); ap.add_argument("--sheets", type=int, nargs="*", default=[]); a = ap.parse_args()
    t0 = time.time(); out = os.path.join(H.WORK, "debug_explore", "신고서반기", f"{datetime.datetime.now():%m%d_%H%M}{'' if a.apply else '_dry'}"); os.makedirs(out)
    res = []
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(H.CDP).contexts[0]; main_pg = H.wehago_main(c)
        for k, w, biz, want, kind in targets(a.sheets):
            sa = None
            try:
                if "익월" in kind:
                    r = ("보류", "반기 익월 — 12월 귀속 지급이 다음 해")
                else:
                    sa, why = P.open_company(c, main_pg, biz, want, "SWTA0101")
                    r = one(sa, w, a.apply, f"{k:02d}", out) if sa else ("확인필요", why)
            except SystemExit as e:
                if "로그인" in str(e): raise
                r = ("확인필요", str(e)[:200])
            except Exception as e:
                r = ("확인필요", "오류 " + (str(e).splitlines() or [repr(e)])[0][:120])
            finally:
                if sa: sa.close()
            res.append((k, *r)); print(f"[{k}] {kind} | {r[0]} | {r[1]}", flush=True)
            time.sleep(2)
    print("\n합계:", {s: [x[0] for x in res if x[1] == s] for s in sorted({x[1] for x in res})})
    print(f"[시간] {time.time() - t0:.0f}초  자료 {out}")


if __name__ == "__main__":
    assert diffs(dict(근로=5, 중도=0, 일용=0, 퇴직=0, 사업=0, 기타=3), {"A01": (1, 9, 5), "A60": (1, 9, 3)}) == {}
    main()
