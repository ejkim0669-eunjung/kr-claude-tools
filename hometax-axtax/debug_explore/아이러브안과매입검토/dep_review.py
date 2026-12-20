# -*- coding: utf-8 -*-
"""아이러브안과 위하고 미상각분감가상각계산 엑셀 검토 (2026-12-19, 일회용, 엑셀만 읽음).

  python -I dep_review.py 미상각분감가상각계산.xlsx 결과.xlsx

줄마다: 상각대상(정률 = 기말 − 전기말누계) × 상각률 × 월수/12 (원 미만 버림), 1,000원(비망가액)은 남김 → 위하고 당기상각비와 대조.
11/30 기준(11개월) 상각비도 같은 식으로 옆 칸에. 상각률 0 인 줄(건물)은 정액 40년(0.025)일 때 금액을 참고로.
"""
import sys, math
import openpyxl
from openpyxl.styles import Font, PatternFill

SRC, DST = sys.argv[1:3]
LEFT = 1000
ws = openpyxl.load_workbook(SRC).active
head = [str(c.value or '').strip() for c in ws[1]]
ix = {h: head.index(h) for h in ('Code', '자산', '취득일', '기말잔액', '전기말상각누계액', '상각대상금액', '년수', '상각률', '월수', '당기상각비', '미상각잔액')}
num = lambda v: float(str(v).replace(',', '')) if v not in (None, '') else 0.0

o = openpyxl.Workbook(); w = o.active; w.title = '감가상각 검토'
w.append(['행', '자산', '취득일', '상각률', '월수', '위하고 당기상각비', '다시 계산(12개월)', '차이', '11/30 기준(11개월)', '검토'])
bad, tot12, tot11, n = [], 0, 0, 0
for r in range(2, ws.max_row + 1):
    v = [c.value for c in ws[r]]
    if not str(v[ix['Code']] or '').isdigit():          # 소계·합계 줄
        continue
    n += 1
    end, acc, rate, mon, dep = (num(v[ix[k]]) for k in ('기말잔액', '전기말상각누계액', '상각률', '월수', '당기상각비'))
    room = max(end - acc - LEFT, 0)
    base = end - acc                                  # 정률 상각대상
    calc12 = min(math.floor(base * rate * mon / 12), room)
    calc11 = min(math.floor(base * rate * 11 / 12), room)
    note = ''
    last = int(str(v[ix['취득일']])[:4]) + int(num(v[ix['년수']])) == 2026   # 내용연수 마지막 해 → 잔액 전부(1,000원 남김)
    if last and rate:
        calc12 = calc11 = room   # shortcut: 끝나는 달이 11월 넘으면 11개월분은 덜 해야 함 — 지금 대상은 모두 10월 이전
        note = '내용연수 마지막 해 — 남은 금액 전부 상각(정상)'
    if rate == 0:
        sl = math.floor(end * 0.025)                  # 건물 정액 40년 참고
        note = f'상각률 0 — 올해 상각 안 함. 정액 40년이면 12개월 {sl:,} / 11개월 {math.floor(sl * 11 / 12):,} — 년수·상각률이 비어 있음, 전에 어떤 방법으로 상각했는지 확인'
        calc12 = calc11 = 0
    elif room == 0 and not last:
        note = '상각 끝(1,000원 남음)'
    w.append([r, v[ix['자산']], v[ix['취득일']], rate, mon, dep, calc12, dep - calc12, calc11, note])
    if dep != calc12:
        bad.append(r)
        for c in w[w.max_row]:
            c.fill = PatternFill('solid', fgColor='FFCC99')
    if rate == 0:
        for c in w[w.max_row]:
            c.fill = PatternFill('solid', fgColor='FFFF99')
    tot12 += dep; tot11 += calc11
w.append(['합계', None, None, None, None, tot12, None, None, tot11, f'{n}개 자산'])
for row in w.iter_rows(min_row=2, min_col=6, max_col=9):
    for c in row:
        c.number_format = '#,##0'
for c in w[1]:
    c.font = Font(bold=True)
w.column_dimensions['B'].width = 40
w.column_dimensions['J'].width = 90
for L in 'FGHI':
    w.column_dimensions[L].width = 15
o.save(DST)

chk = openpyxl.load_workbook(DST).active
assert sum(1 for r in chk.iter_rows(min_row=2, values_only=True) if isinstance(r[0], int)) == n
print(f'자산 {n}개 · 다시 계산과 다른 줄 {len(bad)}개 {bad} · 상각률 0 줄 {[r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value and num(ws.cell(r, ix["상각률"] + 1).value) == 0]}')
print('저장:', DST)
