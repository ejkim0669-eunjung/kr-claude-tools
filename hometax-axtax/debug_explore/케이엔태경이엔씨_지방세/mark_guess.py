# 대조 엑셀 '대조' 시트 J열에 거래처원장(4) 기준 추정 — 4번(T2)·5번(T3)·26번(1/9), 8번(T5)·3·6번 은 단서 없음 표기 (2026-12-16)
import os, openpyxl
from openpyxl.styles import PatternFill
P = os.path.join(os.path.expanduser("~"), "Desktop", "케이엔태경이엔씨_지방세국세_대조_입력안_20261216.xlsx")
O = PatternFill("solid", fgColor="FCE4D6")   # 주황 = 추정
G = {
    3: "추정 단서 없음: 통장·법무사 출금에 없음 — 대표 개인 납부(가수금)·카드 확인 (입력안 T1)",
    4: "추정: 2/6 김석수(법무사) 출금 = 이 세액 + 1,092,000(보수·채권 등) → 법무사 대납. 입력안 T2 대신 2/6 김석수 전표 미지급금→건물로 고치는 방식. 청구서 확인",
    5: "추정: 2/24 김석수(법무사) 출금 = 이 세액 + 수수료일 수 있음 → 입력안 T3 대신 그 전표 고치기. 청구서 확인",
    6: "추정 단서 없음: 통장·법무사 출금에 없음 — 대표 개인 납부(가수금)·카드 확인 (입력안 T4)",
    8: "추정 단서 없음: 4/9 납부라 2월 법무사 출금엔 못 들어감 — 대표 개인 납부·카드 확인 (입력안 T5)",
    26: "추정: 개발부담금(지방세 아님 — 2025·2026 증명서에 없음, 5/29 '개발부담금 용역비'). 맞으면 1/9 전표 미지급금→토지. 고지서 확인",
}
wb = openpyxl.load_workbook(P); ws = wb["대조"]
done = []
for row in ws.iter_rows(min_row=2):
    n = row[0].value
    if n in G:
        old = row[9].value or ""
        row[9].value = G[n] if not old or old.startswith(("추정", "개발부담금 짐작")) else old + " / " + G[n]
        row[9].fill = O; done.append(n)
wb.save(P); print("적은 줄", done)
