# -*- coding: utf-8 -*-
"""아이러브안과 11/30 기준 수입금액 계산 (2026-12-19, 일회용, 엑셀만 읽음).

  python -I income_1130.py 매입매출장.xlsx 수입금액표.xlsx 결과.xlsx

수입 = 카드·현영(위하고 매출장, 전표일자 1/1~11/30) + 공단부담 C·H + 환수금 D(전표 규칙대로 −절댓값) + 본인부담환급 E + 장애인 I + 건생비 J + 의료환수 K(−절댓값)
     (본인부담 B·G 는 카드·현영에 이미 들어 있어 더하고 빼면 0 — 표 비보험계 W = 카드+현영−U(B+G) 와 같은 생각)
11월 진료분 공단부담은 아직 지급 전 → 표 AD(청구합계) 17행('11')·19행('12 청구') 두 후보를 따로 적음.
"""
import re, sys
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill

SRC, TABLE, DST = sys.argv[1:4]
card = defaultdict(int)
for r in openpyxl.load_workbook(SRC, read_only=True).active.iter_rows(min_row=2, values_only=True):
    if r[0] == '매출' and re.fullmatch(r'\d{4}-\d{2}-\d{2}', str(r[1] or '')) and str(r[1]) <= '2026-11-30':
        if str(r[12] or '')[:2] in ('18', '23'):
            card[int(str(r[1])[5:7])] += round(float(r[8] or 0))
v = openpyxl.load_workbook(TABLE, data_only=True)['의료수입금액 최종 2026']
g = lambda c, row: round(float(v[f'{c}{row}'].value or 0))
other = [c for c in 'MNOPQR' if any(g(c, 6 + m) for m in range(1, 12))]   # 건강검진·예방접종 등 (계산에 안 넣음)

o = openpyxl.Workbook(); ws = o.active; ws.title = '11월30일 기준 수입'
head = ['월', '카드·현영(위하고)', '요양 공단 C', '요양 환수 D(−)', '본인부담환급 E', '의료 공단 H', '장애인 I', '건생비 J', '의료 환수 K(−)', '월 수입']
ws.append(head)
total = 0
for m in range(1, 12):
    r = 6 + m
    vals = [card[m], g('C', r), -abs(g('D', r)), g('E', r), g('H', r), g('I', r), g('J', r), -abs(g('K', r))]
    ws.append([m] + vals + [sum(vals)])
    total += sum(vals)
ws.append(['1~11월 합(11월 공단분 빼고)'] + [None] * 8 + [total])
est17, est19 = g('AD', 17), g('AD', 19)
ws.append(['11월 공단분 추정 ① 표 17행(11) 청구합계 AD'] + [None] * 8 + [est17])
ws.append(['11월 공단분 추정 ② 표 19행(12 청구) 청구합계 AD'] + [None] * 8 + [est19])
ws.append(['합계 ①'] + [None] * 8 + [total + est17])
ws.append(['합계 ②'] + [None] * 8 + [total + est19])
ws.append([])
NOTES = ['본인부담(B·G)은 카드·현영에 이미 들어 있어 넣지 않음 — 본인부담을 영수증 없는 현금으로 받은 게 있으면 그만큼 빠짐(표 V 현금/미수금 칸은 비어 있음).',
          '카드·현영은 위하고 매출장 전표일자(승인일) 기준, 공단분은 진료월 기준.',
          '환수금 D·K 는 위하고 전표 규칙(항상 음수)대로. 표 D열은 달마다 부호가 섞여 있음.',
          '11월 공단분은 지급 전이라 청구액으로 추정 — 1~10월 지급결정/청구 비율이 0.88~1.26 으로 들쭉날쭉해 정확하지 않음.',
          '위하고 매출장 원본(2026-12-19 내려받음)은 E 고치기 전 것이라 E 는 고친 표 값을 씀(지금 전표와 같음, 59줄 대조 통과).']
NOTES += ([f'표 {",".join(other)}열(건강검진·예방접종 등)에 값이 있으나 계산에 넣지 않음 — 확인 필요.'] if other else [])
for t in NOTES:
    ws.append([t])
for row in ws.iter_rows(min_row=2, min_col=2, max_col=10):
    for c in row:
        c.number_format = '#,##0'
for c in ws[1]:
    c.font = Font(bold=True)
for r in (13, 16, 17):
    for c in ws[r]:
        c.fill = PatternFill('solid', fgColor='FFFF99')
ws.column_dimensions['A'].width = 40
for L in 'BCDEFGHIJ':
    ws.column_dimensions[L].width = 15
o.save(DST)

# 재검사: 저장본 다시 읽어 월 합과 합계가 맞는지
w = openpyxl.load_workbook(DST).active
mon = [w.cell(r, 10).value for r in range(2, 13)]
assert all(w.cell(r, 10).value == sum(w.cell(r, c).value for c in range(2, 10)) for r in range(2, 13))
assert w.cell(13, 10).value == sum(mon) == total and w.cell(16, 10).value == total + est17
d = lambda x: f"{len(str(abs(x)))}자리" + ("(음수)" if x < 0 else "")
print('재검사 통과 · 1~11월(11월 공단분 제외)', d(total), '· 추정①', d(est17), '· 추정②', d(est19), '· 계산 밖 칸', other or '없음')
print('카드·현영 비중', round(sum(card.values()) / total, 3), '· 11월 카드·현영 있음', bool(card[11]))
print('저장:', DST)
