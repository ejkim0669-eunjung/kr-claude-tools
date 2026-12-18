# 대조 엑셀 '대조' 시트에 2026-12-16 수정한 전표 표기 + 2025분(2/27 완납) 3줄·1/9 참고 줄 추가 — 입력표 시트는 그대로
import os, openpyxl
from openpyxl.styles import PatternFill
P = os.path.join(os.path.expanduser("~"), "Desktop", "케이엔태경이엔씨_지방세국세_대조_입력안_20261216.xlsx")
B = PatternFill("solid", fgColor="BDD7EE")   # 파랑 = 오늘 수정
FIX = {  # 번호 → (위하고 상태, 수정 내용)
    1: "02-27 1번 수정: 미지급금→세금과공과금(본세)+잡손실(가산세 짐작)",
    7: "09-09 1번 수정: 미지급금→세금과공과금(7·9·11·12번 합)+잡손실(가산세 짐작)",
    9: "09-09 1번 수정 (7번과 같은 전표)", 11: "09-09 1번 수정 (7번과 같은 전표)", 12: "09-09 1번 수정 (7번과 같은 전표)",
    14: "11-30 2번 수정: 미지급금→세금과공과금+잡손실(가산세 3% 정확히 맞음)",
    16: "10-23 1번 수정: 미지급금→건물(지하수 공사가 건물로 잡혀 있음)",
}
wb = openpyxl.load_workbook(P); ws = wb["대조"]
if ws.cell(1, 10).value != "수정(2026-12-16)":
    ws.cell(1, 10, "수정(2026-12-16)").font = ws.cell(1, 1).font.copy()
for row in ws.iter_rows(min_row=2):
    n = row[0].value
    if n in FIX:
        row[6].value = "✔ 수정함"; row[6].fill = B; row[9].value = FIX[n]
have = {r[0].value for r in ws.iter_rows(min_row=2)}
ADD = [
    (23, "지방(2025분)", "재산세(건축물)·지역자원·교육세", "2025-07", "2026-02-27", 429790, "✔ 수정함", "02-27 1번 (1번과 같은 전표)", "", "02-27 1번 수정에 포함"),
    (24, "지방(2025분)", "재산세(토지)·지방교육세", "2025-09", "2026-02-27", 11906760, "✔ 수정함", "02-27 1번 (1번과 같은 전표)", "", "02-27 1번 수정에 포함"),
    (25, "지방(2025분)", "주민세(사업소분)·지방교육세", "2025-10", "2026-02-27", 55000, "✔ 수정함", "02-27 1번 (1번과 같은 전표)", "", "02-27 1번 수정에 포함"),
    (26, "참고", "01-09 남양주시 출금(9자리) — 지방세 아님", "", "2026-01-09", None, "확인필요", "01-09 3번 미지급금만", "", "개발부담금 짐작 — 고지서 확인 전 수정 안 함"),
]
for a in ADD:
    if a[0] in have: continue
    ws.append(list(a)); r = ws.max_row
    ws.cell(r, 6).number_format = "#,##0"
    ws.cell(r, 7).fill = B if a[6].startswith("✔") else PatternFill("solid", fgColor="FFEB9C")
ws.column_dimensions["J"].width = 60
wb.save(P); print("저장", P)
