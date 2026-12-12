# 에이블투앤티포 경조사비 입력표(wehago_journal_entry_axtax.py 형식), 날짜순. 2026-12-11 사용자: 20만원·81300·25300·결혼식일/별세일(없으면 발인일)
import os, openpyxl
from openpyxl.styles import PatternFill
AMT = 200000
EV = [  # (일자, 적요, 날짜 근거)
 ("2026-01-29", "조의금 故김윤영", "별세일 없음→발인일"),
 ("2026-02-07", "축의금 준호·예지 결혼", "예식일"),
 ("2026-02-22", "축의금 유진·수현 결혼", "예식일"),
 ("2026-02-23", "조의금 故이재원", "별세·발인일 없음→부고 문자 받은 날"),
 ("2026-03-07", "축의금 강경석 결혼", "예식일"),
 ("2026-03-11", "조의금 故서장주", "별세일"),
 ("2026-03-15", "축의금 남민우·조정선 결혼", "예식일"),
 ("2026-03-21", "축의금 정웅희·이수지 결혼", "예식일"),
 ("2026-03-21", "축의금 장도현 결혼", "예식일"),
 ("2026-03-28", "축의금 김희건·조민아 결혼", "예식일"),
 ("2026-04-02", "조의금 故손순심", "별세일 없음→발인일"),
 ("2026-04-09", "조의금 故서서규", "별세일"),
 ("2026-04-11", "축의금 정우진·유진주 결혼", "예식일"),
 ("2026-04-12", "조의금 이우진 부인상", "문자 '12일 9시30분'을 별세로 봄(짐작), 발인 4/14"),
 ("2026-04-25", "축의금 김장한·박진영 결혼", "예식일"),
 ("2026-04-25", "축의금 제이아트웨딩홀 페디스홀 결혼", "예식일(청첩장에 이름 안 보임)"),
 ("2026-05-09", "조의금 故선삼례", "별세일 없음→발인일"),
 ("2026-05-10", "조의금 조윤성 부친상", "별세일 없음→발인일"),
 ("2026-05-14", "조의금 故남궁복", "별세일"),
 ("2026-06-28", "조의금 故서병주", "별세일"),
]
EV.sort(key=lambda e: e[0])  # 같은 날은 넣은 순서 유지
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요", "거래처코드", "날짜 근거"])
yel = PatternFill("solid", fgColor="FFFF00")
for i, (d, rm, why) in enumerate(EV, 1):
    for side, code, nm in (("차변", "81300", "접대비(기업업무추진비)"), ("대변", "25300", "미지급금")):
        ws.append([f"경조{i:02d}", d, side, code, nm, AMT, rm, None, why])
        if "짐작" in why or "없음" in why:
            ws.cell(ws.max_row, 9).fill = yel
        ws.cell(ws.max_row, 6).number_format = "#,##0"
for col, w in zip("ABCDEFGHI", (8, 12, 6, 9, 22, 11, 34, 11, 44)):
    ws.column_dimensions[col].width = w
out = os.path.join(os.path.expanduser("~"), "Desktop", "에이블투앤티포_경조사비_입력표_20261211.xlsx")
wb.save(out)
# 저장 뒤 재검사
r = list(openpyxl.load_workbook(out)["입력표"].iter_rows(min_row=2, values_only=True))
assert len(r) == 40 and sum(x[5] for x in r if x[2] == "차변") == sum(x[5] for x in r if x[2] == "대변") == AMT * 20
assert [x[1] for x in r] == sorted(x[1] for x in r)
print("저장·재검사 통과:", out, "전표", len(r) // 2, "줄", len(r))
