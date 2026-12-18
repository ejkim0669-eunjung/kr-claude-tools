# 거래처원장_20261216 (4).xlsx 각 줄 옆(I열)에 세금 관련 추정 표기 — 원본은 작업폴더에 백업, 값 칸은 안 건드림
import sys, openpyxl
from openpyxl.styles import PatternFill, Font
sys.stdout.reconfigure(encoding="utf-8")
P = r"C:\Users\admin\Downloads\거래처원장_20261216 (4).xlsx"
Y, G = PatternFill("solid", fgColor="FFEB9C"), PatternFill("solid", fgColor="EDEDED")
NOTE = {  # (날짜, 적요 앞부분) → (추정, 세금관련?)
    ("01-09", "남양주시"): ("추정: 개발부담금(지방세 아님 — 2025·2026 지방세 증명서에 없음, 5/29 '개발부담금 용역비' 있음). 맞으면 토지 원가. 고지서 확인", True),
    ("02-06", "김석수"): ("추정: 법무사 대납 건물신축 취득세·교육세·농특세(2026 증명서 4번, 2/6 완납, 입력안 T2) + 나머지 1,092,000(보수·채권 등). 청구서 확인", True),
    ("02-13", "김석수"): ("추정: 증명서 세금과 금액 안 맞음 — 세금 아닌 등기 비용·채권 등. 청구서 확인", True),
    ("02-24", "김석수"): ("추정: 말소 등록면허세(2026 증명서 5번, 2/12 완납, 입력안 T3) + 수수료일 수 있음. 청구서 확인", True),
}
wb = openpyxl.load_workbook(P); ws = wb.active
ws.cell(1, 9, "세금 관련 추정(2026-12-16)").font = Font(bold=True)
n = 0
for r in range(2, ws.max_row + 1):
    d, rem = ws.cell(r, 1).value, str(ws.cell(r, 2).value or "")
    if not d:
        continue
    hit = [v for (dd, k), v in NOTE.items() if dd == d and rem.startswith(k)]
    txt, tax = hit[0] if hit else ("세금 아님(공사·용역 업체)", False)
    c = ws.cell(r, 9, txt); c.fill = Y if tax else G; n += 1
ws.column_dimensions["I"].width = 90
wb.save(P); print("표기", n, "줄")
