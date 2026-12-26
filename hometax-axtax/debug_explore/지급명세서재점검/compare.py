# 값\*.json (위하고 1~12월) ↔ '…지급명세서 수정.xlsx' 전 구역 대조 → 결과 엑셀. 위하고·원본 엑셀 안 건드림.
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter as L
import wehago_paystmt_year_check_axtax as W, wehago_paystmt_sheet_axtax as S
# 2026-12-25 위하고 재조회로 확인한 원인 (시트, 구역, 월) — 엑셀을 고치면 지울 것
MEMO = {(31, "퇴직", 9): "위하고 지급월은 10월. 세액 두 칸은 머리글보다 한 칸 왼쪽에 적힘", (31, "퇴직", 10): "엑셀은 9월 줄에 적힘(위하고 지급월 10월)",
        (37, "일용", 7): "엑셀은 사업 칸에 적힘", (37, "일용", 8): "엑셀은 사업 칸에 적힘", (37, "사업", 7): "위하고에는 일용으로 들어 있음", (37, "사업", 8): "위하고에는 일용으로 들어 있음",
        (40, "기타", 4): "위하고 지급월은 5월", (40, "기타", 5): "엑셀은 4월 줄에 적힘", (6, "퇴직", 3): "금액은 같음, 위하고는 한 사람 한 줄",
        (31, "근로", "합계"): "계·합계 줄에 이 열 수식이 없음", (31, "중도퇴사", "합계"): "계·합계 줄에 이 열 수식이 없음",
        (35, "근로", "합계"): "합계 수식이 '1~5월 계' 대신 6월 칸을 더함(=C12+C19)", (41, "일용", "합계"): "합계 수식이 소계 줄까지 더함(=SUM(C25:C37))"}
Z = dict(인원=0, 금액=0, 소득세=0, 주민세=0)
num = lambda v: round(v) if isinstance(v, (int, float)) else 0


def right_off(ws, r):
    """오른쪽 구역(퇴직·기타·중도퇴사)의 '인원' 머리글이 J 에서 몇 칸 밀렸나 (31번 시트 = 1)."""
    h = next((x for x in range(r, 3, -1) if str(ws.cell(x, 3).value or "").strip() == "인원"), None)
    return next((c - 10 for c in (10, 11) if h and str(ws.cell(h, c).value or "").strip() == "인원"), 0)


def etc_rows(ws, wsf, sec, data, sh):
    out = []
    for m in range(1, 13):
        if m + sh > 12:
            continue
        r, cols = S.section_cells(ws, wsf, sec, m)
        if not r:
            out.append((m, "", "월 줄 없음", None, None)); continue
        if right_off(ws, r):
            h = next(x for x in range(r, 3, -1) if str(ws.cell(x, 3).value or "").strip() == "인원"); side = range(10, 17) if sec in ("퇴직", "기타") else range(3, 10)
            cols = {t: [c for c in side if str(ws.cell(h, c).value or "").strip() == t][:1] for t in cols}
        for col, key, old, new, kind in S.compare_section(ws, wsf, r, cols, data.get(f"{W.Y}{m + sh:02d}", Z)):
            if kind == "multi":
                old = sum(old); kind = "same" if num(old) == new else "diff"
            if kind != "same" and num(old) != new:
                out.append((m, f"{L(col)}{r}", key, old, new))
    return out


def check(ws, wsf, j):
    """[(구역, 월, 칸, 항목, 엑셀, 위하고, 메모)], [못 본 것], 맞은 칸 수"""
    bad, miss, ok = [], [], 0
    p = j.get("근로", {"오류": "안 읽음"})
    if "오류" in p:
        miss.append("근로: " + p["오류"])
    else:
        if p.get("표시모름"):
            miss.append(f"근로: 과세·비과세 표시 모르는 항목 {p['표시모름']}")
        for q in p.get("증명", []):
            if q["두화면같음"] is False:
                miss.append(f"근로 {q['월']}월: 급여자료입력과 현황 합이 다름")
        settle = p.get("공제항목", {})
        for m in range(1, 13):
            r = S.month_row(ws, m); w = p["월"].get(str(m)) or dict(인원=0, 과세=0, 비과세=0, 총지급=0, 소득세=0, 주민세=0)
            if not r:
                miss.append(f"근로 {m}월 줄 없음"); continue
            mean, _ = S.col_meaning(wsf, r)
            non = [c for c, k in mean.items() if k in ("비과세", "비과세미제출")]
            seen = False
            for c, k in sorted(mean.items()):
                if k in ("비과세", "비과세미제출"):
                    if seen:
                        continue
                    seen = True; old = sum(num(ws.cell(r, x).value) for x in non); new = w["비과세"]; k = "비과세"
                else:
                    old, new = ws.cell(r, c).value, w[k]
                if new is None:
                    miss.append(f"근로 {m}월 {k}: 위하고 과세 나눔 못 봄"); continue
                if num(old) == new:
                    ok += 1; continue
                if k in ("소득세", "주민세") and not right_off(ws, r) and num(ws.cell(r, 10).value) and num(old) + num(ws.cell(r, 12 if k == "소득세" else 13).value) == new:
                    ok += 1; miss.append(f"{m}월 {k}: 중도퇴사 정산세액을 옆 칸에 따로 적음 — 더하면 위하고와 같음 (참고)"); continue
                memo = ""
                if k in ("소득세", "주민세"):
                    y = settle.get("연말정산소득세" if k == "소득세" else "연말정산지방소득세", {}).get(str(m), 0)
                    if y and num(old) == new + y:
                        memo = "엑셀 = 위하고 + 연말(중도)정산 세액"
                for d in (-1, 1):
                    x = p["월"].get(str(m + d))
                    if x and k != "인원" and num(old) and num(old) == x.get(k):
                        memo = f"엑셀 값 = 위하고 {m + d}월 값과 똑같음 (우연일 수 있음, 확인)"
                if not memo and not num(old): memo = "엑셀 빈칸"
                if k == "인원" and num(ws.cell(r, 10).value) and not right_off(ws, r) and num(old) + num(ws.cell(r, 10).value) == new: memo = "중도퇴사 인원을 더하면 위하고와 같음"
                skip = ws.title in S.SKIP and k in ("과세", "비과세") and num(ws.cell(r, next((x for x, y in mean.items() if y == "총지급"), 1)).value) == w["총지급"]
                bad.append(("근로 과세나눔(참고)" if skip else "근로", m, f"{L(c)}{r}", k, old, new, memo))
    q = j.get("그외", {"오류": "안 읽음"})
    if "오류" in q:
        miss.append("일용·퇴직·사업·기타: " + str(q["오류"])); q = {}
    for sec in ("일용", "퇴직", "사업", "기타"):
        d = q.get(sec)
        if isinstance(d, str) or d is None:
            if q: miss.append(f"{sec}: {d}")
            continue
        sh = S.SHIFT.get(ws.title, {}).get(sec, 0)
        b = etc_rows(ws, wsf, sec, d, sh); memo = "엑셀 월 = 위하고 지급월-1" if sh else ""
        if b and not sh:
            b1 = etc_rows(ws, wsf, sec, d, 1)
            if len(b1) < len(b):
                memo = f"한 달 밀려 적으면 다른 칸 {len(b)}→{len(b1)}개 (익월 지급으로 보임)"
                b = b1 if not b1 else b
                if not b1: miss.append(f"{sec}: 엑셀 월 = 위하고 지급월-1 로 전부 일치 (참고)")
        ok += 48 - len(b); bad += [(sec, *x, memo) for x in b]
    # 합계줄: 값 있는 달의 합 = 합계 줄
    heads = [r for r in range(1, 70) if str(ws.cell(r, 2).value or "").strip() == "월"]
    for i, (h, nm) in enumerate(zip(heads, (("근로", "중도퇴사"), ("일용", "퇴직"), ("사업", "기타")))):
        t = [r for r in range(h + 1, h + 19) if str(ws.cell(r, 2).value or "").strip() == "합계"]
        mr = [r for r in range(h + 1, h + 19) if isinstance(ws.cell(r, 2).value, (int, float))]
        if len(t) != 1 or len(mr) != 12:
            miss.append(f"{nm[0]} 합계줄 {len(t)}개·월줄 {len(mr)}개"); continue
        for side, cols in ((nm[0], range(3, 9)), (nm[1], range(10, 14))):
            groups = [[4, 5, 6] if i and side == nm[0] and c == 4 else [c] for c in cols if not (i and side == nm[0] and c in (5, 6))]
            for g in groups:
                a = sum(num(ws.cell(r, c).value) for r in mr for c in g); b = sum(num(ws.cell(t[0], c).value) for c in g)
                if a != b:
                    bad.append((side, "합계", f"{L(g[0])}{t[0]}", "합계 수식", b, a, "월별 합과 합계줄이 다름(오른쪽 값 = 월별 합)"))
    # 중도퇴사: 위하고 올해 퇴사자(퇴사월)와 견줌 — 참고용
    if "월" in p:
        ex = {m: [num(ws.cell(S.month_row(ws, m), c + right_off(ws, S.month_row(ws, m))).value) for c in (10, 11, 12, 13)] for m in range(1, 13) if S.month_row(ws, m)}
        for m in range(1, 13):
            t = p.get("퇴사", {}).get(str(m)); e = ex.get(m, [0] * 4)
            if (t or {}).get("인원", 0) != e[0]:
                bad.append(("중도퇴사(참고)", m, "J", "퇴사 인원", e[0], (t or {}).get("인원", 0), "위하고 사원 퇴사일 기준"))
    return bad, miss, ok


def main():
    v = openpyxl.load_workbook(W.XLSX, data_only=True); f = openpyxl.load_workbook(W.XLSX)
    wb = openpyxl.Workbook(); s1 = wb.active; s1.title = "회사별 요약"; s2 = wb.create_sheet("다른 칸")
    s1.append(["시트", "거래처", "결과", "다른 칸", "맞은 칸", "참고·못 본 것", "위하고 읽은 때"])
    s2.append(["시트", "거래처", "구역", "월", "칸", "항목", "엑셀", "위하고", "차이(엑셀-위하고)", "메모"])
    for k, ws in enumerate(v.worksheets, 1):
        if ws.title in ("양식", "간이지급명세서 명단", "Sheet13"): continue
        if "플레이모도" in ws.title:
            s1.append([k, ws.title, "제외", None, None, "사용자 지정 제외"]); continue
        fn = os.path.join(W.OUT, ws.title.strip() + ".json")
        if not os.path.exists(fn):
            print(k, "아직 안 읽음"); s1.append([k, ws.title, "안 읽음"]); continue
        j = json.load(open(fn, encoding="utf-8")); bad, miss, ok = check(ws, f[ws.title], j)
        bad = [(*b[:6], MEMO.get((k, b[0], b[1])) or b[6]) for b in bad]
        real = [b for b in bad if "참고" not in b[0]]
        note = [x for x in miss if "(참고)" not in x]
        st = "다름" if real else ("일부 못 봄" if note else "같음")
        if ws.title in S.SKIP: miss.append("과세/비과세 나눔은 위하고와 달라도 두기로 한 곳(사용자 지정)")
        s1.append([k, ws.title, st, len(real), ok, " / ".join(miss), j.get("읽은때")])
        for b in bad:
            s2.append([k, ws.title, *b[:4], b[4], b[5], num(b[4]) - num(b[5]) if b[5] is not None else None, b[6] if len(b) > 6 else ""])
        print(k, st, len(real), "맞음", ok, "|", " ".join(f"{a[0]}{a[1]}월{a[3]}{'*' if a[6] else ''}" for a in bad)[:330], "|", " / ".join(miss)[:200])
    for s, ws_ in ((s1, [6, 26, 10, 8, 8, 70, 17]), (s2, [6, 26, 14, 6, 7, 12, 15, 15, 16, 48])):
        for i, w in enumerate(ws_, 1): s.column_dimensions[L(i)].width = w
        for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDDDDD")
        s.freeze_panes = "C2"; s.auto_filter.ref = s.dimensions
    for r in s2.iter_rows(min_row=2, min_col=7, max_col=9):
        for c in r: c.number_format = "#,##0"
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(W.OUT), "결과.xlsx")
    wb.save(out); print("저장", out)


if __name__ == "__main__":
    main()
