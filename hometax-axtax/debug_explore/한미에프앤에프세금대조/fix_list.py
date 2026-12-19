# -*- coding: utf-8 -*-
"""엑셀만: 계정구분점검(확인후보) + 세금납부 위하고대조(없음) → 바탕화면 한미에프앤에프_수정정리_YYYYMMDD.xlsx (요약·상세). 2026-12-18"""
import sys, os, glob, datetime as dt
sys.stdout.reconfigure(encoding="utf-8")
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
acct_f = sorted(glob.glob(os.path.join(DESK, "한미에프앤에프_계정구분점검_*.xlsx")))[-1]
tax_f = sorted(glob.glob(os.path.join(DESK, "한미에프앤에프_세금납부_위하고대조_*.xlsx")))[-1]

# (우선, 구분, 지금 계정, 거래처(포함), 판정 낱말(포함), 바꿀 계정, 할 일)
GROUPS = [
 ("1 고침", "계정 변경", "83100", "사리주유소", "", "82200 차량유지비", "주유 → 차량유지비"),
 ("1 고침", "계정 변경", "83100", "한미운송", "", "82400 운반비", "운송 → 운반비"),
 ("1 고침", "계정 변경", "81700", "국민연금", "", "51700 세금과공과금", "11·12월만 판관 — 나머지 10건은 제조 517"),
 ("1 고침", "계정 변경", "51100", "휴게소", "", "81200 여비교통비", "휴게소 → 여비교통비"),
 ("1 고침", "계정 변경", "81100", "휴게소", "", "81200 여비교통비", "휴게소 → 여비교통비"),
 ("1 고침", "계정 변경", "81100", "죽전영업소", "", "81200 여비교통비", "휴게소 → 여비교통비"),
 ("1 고침", "계정 변경", "83000", "휴게소", "", "81200 여비교통비", "휴게소 → 여비교통비"),
 ("1 고침", "계정 변경", "51100", "에스피씨삼립", "", "81200 여비교통비", "휴게소 매장 → 여비교통비"),
 ("2 확인", "확인 필요", "81900", "덕산식품", "", "41100 임대료수입?", "★금액 큼. 같은 거래처가 임대료수입 12건 — 받는 임대료가 비용으로 들어갔는지"),
 ("2 확인", "확인 필요", "93000", "케이티", "", "81400 통신비?", "환급·할인이면 그대로, 요금 차감이면 통신비"),
 ("2 확인", "확인 필요", "93000", "국민연금", "", "51700 세금과공과금?", "환급이면 그대로"),
 ("2 확인", "확인 필요", "93000", "한국전력", "", "51600 전력비?", "환급·할인이면 그대로"),
 ("2 확인", "확인 필요", "", "", "81300 접대비", "81300 접대비?", "같은 식당이 복리후생비·접대비로 나뉨"),
 ("2 확인", "확인 필요", "81300", "", "복리후생비", "복리후생비?", "같은 식당이 복리후생비·접대비로 나뉨"),
 ("3 그대로", "참고", "81900", "주안애정보통신", "", "그대로(렌탈)", "렌탈이면 임차료 맞음"),
]
TAX = [("2026-03-26", "1 고침", "일반전표 없음 — 817 세금과공과금 추가 검토 (매입매출·카드 전표는 안 찾아봄)"),
       ("2026-12-09", "1 고침", "일반전표 없음 — 12월 아직 미입력일 수 있음"),
       ("2025-06-27", "3 그대로", "2025 신고 끝난 해 — 확인만"),
       ("2025-01-14", "3 그대로", "2025 신고 끝난 해 — 확인만 (전표 금액이 PDF 보다 큼)")]

cand = list(load_workbook(acct_f, read_only=True)["확인후보"].iter_rows(values_only=True))[1:]
used, detail, summ = set(), [], []
for pri, kind, code, trade, judge, to, todo in GROUPS:
    hit = [i for i, r in enumerate(cand) if i not in used and (not code or str(r[2]).startswith(code))
           and trade in f"{r[5] or ''}{r[4] or ''}" and judge in str(r[8] or "")]
    if not hit: continue
    used.update(hit)
    rs = [cand[i] for i in hit]
    summ.append([pri, kind, f"{rs[0][2][:3]} {rs[0][3]}" if code else "여러 계정", trade or "식당 여러 곳", len(rs),
                 sum((r[6] or 0) + (r[7] or 0) for r in rs if isinstance(r[6] or 0, (int, float))), to, todo, "계정구분점검"])
    for r in rs: detail.append([pri, "계정구분", *r[:8], to, todo])
rest = [cand[i] for i in range(len(cand)) if i not in used]
summ.append(["3 그대로", "참고", "여러 계정", "가스·통신·회비 등 낱말로만 걸린 줄", len(rest),
             sum((r[6] or 0) + (r[7] or 0) for r in rest), "대부분 그대로", "낱말 판정 — 대부분 지금 계정이 맞아 보임", "계정구분점검"])
for r in rest: detail.append(["3 그대로", "계정구분", *r[:8], "", "낱말 판정"])

tx = list(load_workbook(tax_f, read_only=True).active.iter_rows(values_only=True))[1:]
for day, pri, todo in TAX:
    r = [x for x in tx if x[3] == day and x[5] == "없음"]
    assert len(r) == 1, f"세금 대조에 {day} 없음 줄 {len(r)}개"
    r = r[0]
    summ.append([pri, "세금 납부", r[1], f"{r[0]} 납부일 {day}", 1, r[4], "", todo, "세금납부대조"])
    detail.append([pri, "세금납부", day, "", "", r[1], f"{r[0]} 귀속 {r[2]}", "", r[4], None, "", todo])

summ.sort(key=lambda x: (x[0], x[1] != "세금 납부"))
detail.sort(key=lambda x: (x[0], x[1], str(x[4]), str(x[2])))
wb = Workbook(); ws = wb.active; ws.title = "요약"
ws.append([f"한미에프앤에프 수정 정리 — 계정구분점검({os.path.basename(acct_f)}) + 세금납부 위하고대조. 판정은 짐작, 위하고는 안 고침"])
ws.append(["우선", "구분", "지금 계정", "거래처·내용", "건수", "금액", "바꿀 계정", "할 일", "출처"])
for x in summ: ws.append(x)
ws2 = wb.create_sheet("상세")
ws2.append(["우선", "출처", "일자", "번호", "계정코드", "계정과목", "적요", "거래처", "차변", "대변", "바꿀 계정", "할 일"])
for x in detail: ws2.append(x)
fills = {"1": "FCE4D6", "2": "FFF2CC", "3": None}
for sh, hdr, money in ((ws, 2, (5,)), (ws2, 1, (8, 9))):
    for c in sh[hdr]: c.font = Font(bold=True)
    for row in sh.iter_rows(min_row=hdr + 1):
        f = fills.get(str(row[0].value)[:1])
        for c in row:
            if f: c.fill = PatternFill("solid", fgColor=f)
        for k in money: row[k].number_format = "#,##0"
    sh.freeze_panes = sh.cell(hdr + 1, 1); sh.auto_filter.ref = f"A{hdr}:{sh.cell(hdr, sh.max_column).column_letter}{sh.max_row}"
ws["A1"].font = Font(bold=True)
for k, w in zip("ABCDEFGHI", (9, 10, 20, 30, 6, 14, 20, 55, 13)): ws.column_dimensions[k].width = w
for k, w in zip("ABCDEFGHIJKL", (9, 9, 11, 7, 9, 16, 36, 24, 12, 12, 18, 40)): ws2.column_dimensions[k].width = w
out = os.path.join(DESK, f"한미에프앤에프_수정정리_{dt.date.today():%Y%m%d}.xlsx")
wb.save(out)

# 재검사: 계정구분 후보는 전부 한 번씩, 세금 4건, 요약 건수 합 = 상세 줄 수
w2 = load_workbook(out)
n_det = w2["상세"].max_row - 1; n_sum = sum(r[4].value for r in w2["요약"].iter_rows(min_row=3))
assert n_det == len(cand) + len(TAX) == n_sum, (n_det, len(cand), n_sum)
print("요약", len(summ), "줄 / 상세", n_det, "줄 (계정구분 후보", len(cand), "+ 세금", len(TAX), ") — 재검사 같음")
for x in summ: print(x[0], x[1], x[2], x[3], x[4], "건")
print("저장", out)
