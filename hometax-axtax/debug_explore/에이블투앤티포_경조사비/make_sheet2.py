# 에이블투앤티포 경조사비 2차(부고 4·청첩 1), 2026-12-11. 기준은 make_sheet.py 와 같음(사용자 결정) + 미지급금 거래처코드 00387 이태희
import os, openpyxl
from openpyxl.styles import PatternFill
AMT = 200000
EV = [
 ("2026-09-17", "조의금 故한영자", "별세일(부고에 연도 없음→2026 짐작)"),
 ("2026-10-01", "조의금 故김형애", "별세일(소천)"),
 ("2026-10-06", "조의금 故박용이", "별세일 없음→발인일"),
 ("2026-10-19", "조의금 故홍성표", "별세일"),
 ("2026-12-19", "축의금 이규동·이선아 결혼", "예식일(오늘 뒤 날짜)"),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요", "거래처코드", "거래처", "날짜 근거"])
yel = PatternFill("solid", fgColor="FFFF00")
for i, (d, rm, why) in enumerate(EV, 1):
    for side, code, nm, tc, tn in (("차변", "81300", "접대비(기업업무추진비)", None, rm), ("대변", "25300", "미지급금", "00387", "이태희")):
        ws.append([f"경조{i:02d}", d, side, code, nm, AMT, rm, tc, tn, why])
        if "짐작" in why or "없음" in why or "뒤" in why:
            ws.cell(ws.max_row, 10).fill = yel
        ws.cell(ws.max_row, 6).number_format = "#,##0"
out = os.path.join(os.path.expanduser("~"), "Desktop", "에이블투앤티포_경조사비_입력표_2차_20261211.xlsx")
wb.save(out)
r = list(openpyxl.load_workbook(out)["입력표"].iter_rows(min_row=2, values_only=True))
assert len(r) == 10 and sum(x[5] for x in r if x[2] == "차변") == sum(x[5] for x in r if x[2] == "대변") == AMT * 5
print("저장·재검사 통과:", out)
