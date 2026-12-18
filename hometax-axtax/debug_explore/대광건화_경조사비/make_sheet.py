# 대광건화 경조사비(부고 7·청첩 6), 2026-12-14. 사용자: 건당 20만원, 대변 10100 현금. 날짜 기준은 에이블투앤티포와 같음(별세일, 없으면 발인일 / 예식일)
import os, openpyxl
from openpyxl.styles import PatternFill
AMT = 200000
EV = [
 ("2026-01-10", "축의금 임태우·최지혜 결혼", "예식일"),
 ("2026-01-31", "조의금 故이연옥", "별세일 없음→발인일"),
 ("2026-02-08", "축의금 성완·다훈 결혼", "예식일"),
 ("2026-07-04", "축의금 권태균·홍정민 결혼", "예식일"),
 ("2026-08-22", "축의금 김호연·김은채 결혼", "예식일"),
 ("2026-08-23", "축의금 유혁·유하영 결혼", "예식일"),
 ("2026-09-29", "조의금 故정채덕", "선종일"),
 ("2026-10-13", "조의금 故유수 마리아(원용대 모친)", "별세일 없음→장례미사일(연도 없음→2026 짐작, 화요일 맞음)"),
 ("2026-11-26", "조의금 故김진섭", "별세일"),
 ("2026-12-02", "조의금 故이옥자", "별세일 없음→발인일"),
 ("2026-12-05", "조의금 故장효견", "별세일 없음→발인일"),
 ("2026-12-05", "축의금 결혼(동화고옥 선릉점)", "예식일, 청첩장에 이름 안 보임"),
 ("2026-12-08", "조의금 故권철", "별세일(소천, 연도 없음→발인 2026-12-11로 2026)"),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요", "거래처코드", "거래처", "날짜 근거"])
yel = PatternFill("solid", fgColor="FFFF00")
for i, (d, rm, why) in enumerate(EV, 1):
    for side, code, nm, tc, tn in (("차변", "81300", "접대비(기업업무추진비)", None, rm), ("대변", "10100", "현금", None, None)):
        ws.append([f"경조{i:02d}", d, side, code, nm, AMT, rm, tc, tn, why])
        if any(k in why for k in ("짐작", "없음", "안 보임")):
            ws.cell(ws.max_row, 10).fill = yel
        ws.cell(ws.max_row, 6).number_format = "#,##0"
out = os.path.join(os.path.expanduser("~"), "Desktop", "대광건화_경조사비_입력표_20261214.xlsx")
wb.save(out)
r = list(openpyxl.load_workbook(out)["입력표"].iter_rows(min_row=2, values_only=True))
assert len(r) == 26 and sum(x[5] for x in r if x[2] == "차변") == sum(x[5] for x in r if x[2] == "대변") == AMT * 13
print("저장·재검사 통과:", out)
