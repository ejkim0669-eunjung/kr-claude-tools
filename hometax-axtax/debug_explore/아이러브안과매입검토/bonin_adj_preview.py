# -*- coding: utf-8 -*-
"""아이러브안과 1~10월 본인부담 중복 조정 분개 미리보기 (2026-12-19, 일회용, 엑셀만 읽고 씀 — 위하고 안 건드림).

  python -I bonin_adj_preview.py 매입매출장.xlsx 수입금액표.xlsx 결과.xlsx [일자 YYYY-MM-DD]

본인부담은 카드·현영(일반의료수입)에 이미 들어 있는데 요양·의료급여(본인) 현금 전표로 한 번 더 잡힘.
조정 = 차 41400 건강보험수입(1~10월 B) · 차 41500 의료보호수입(1~10월 G) / 대 10100 현금(합).
금액은 위하고 (본인) 전표 합을 쓰고, 표 B·G 와 달마다 같아야만 입력표를 만듦(다르면 멈춤).
결과 '입력표' 시트는 wehago_journal_entry_axtax.py 형식(전표·일자·구분·계정코드·계정과목·금액·적요).
"""
import re, sys
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill

SRC, TABLE, DST = sys.argv[1:4]
DAY = sys.argv[4] if len(sys.argv) > 4 else "2026-11-30"
MONTHS = range(1, 11)
slip = defaultdict(int); n = defaultdict(int)
for r in openpyxl.load_workbook(SRC, read_only=True).active.iter_rows(min_row=2, values_only=True):
    if r[0] != '매출' or not re.fullmatch(r'\d{4}-\d{2}-\d{2}', str(r[1] or '')):
        continue
    nm = str(r[5] or '').strip()
    if nm in ('요양급여(본인)', '의료급여(본인)'):
        k = (int(str(r[1])[5:7]), nm[:2]); slip[k] += round(float(r[8] or 0)); n[k] += 1
v = openpyxl.load_workbook(TABLE, data_only=True)['의료수입금액 최종 2026']
g = lambda c, row: round(float(v[f'{c}{row}'].value or 0)) if isinstance(v[f'{c}{row}'].value, (int, float)) else 0

o = openpyxl.Workbook(); ws = o.active; ws.title = '월별 대조'
ws.append(['월', '표 B 요양 본인', '위하고 요양급여(본인)', '전표수', '같음', '표 G 의료 본인', '위하고 의료급여(본인)', '전표수', '같음'])
bad = []; sumB = sumG = 0
for m in MONTHS:
    B, G = g('B', 6 + m), g('G', 6 + m)
    sb, sg = slip[(m, '요양')], slip[(m, '의료')]
    okB, okG = B == sb, G == sg
    if not (okB and okG):
        bad.append(m)
    ws.append([m, B, sb, n[(m, '요양')], '같음' if okB else '★다름', G, sg, n[(m, '의료')], '같음' if okG else '★다름'])
    sumB += sb; sumG += sg
ws.append(['1~10월 합', None, sumB, None, None, None, sumG])
for m in (11, 12):   # 11·12월은 아직 본인 전표·표 B·G 없어야 함(있으면 알림)
    if slip[(m, '요양')] or slip[(m, '의료')] or g('B', 6 + m) or g('G', 6 + m):
        ws.append([m, '★본인 전표 또는 표 B·G 있음 — 조정 범위 다시 볼 것'])
if bad:
    o.save(DST); raise SystemExit(f"표와 위하고가 다른 달 {bad} — 입력표 만들지 않음, {DST} 월별 대조 시트 확인")

e = o.create_sheet('입력표')
e.append(['전표', '일자', '구분', '계정코드', '계정과목', '금액', '적요'])
REM = '본인부담 중복 조정(1~10월)'
e.append(['T1', DAY, '차변', '41400', '건강보험수입', sumB, REM])
e.append(['T1', DAY, '차변', '41500', '의료보호수입', sumG, REM])
e.append(['T1', DAY, '대변', '10100', '현금', sumB + sumG, REM])

nt = o.create_sheet('안내')
for t in ['★미리보기 — 위하고에는 아직 아무것도 넣지 않음.',
          '이유: 본인부담은 카드·현금영수증 매출(일반의료수입)에 이미 들어 있는데, 요양·의료급여(본인) 현금 전표(대 41400·41500, 차 현금)로 한 번 더 잡힘.',
          '조정: 차 41400·41500 / 대 10100 현금 — 수입과 현금을 함께 줄임. 금액 = 1~10월 위하고 (본인) 전표 합 = 수입금액표 B·G.',
          f'일자 {DAY}(결산 기준일)로 한 전표 — 달마다 나누려면 말할 것.',
          '확인할 것: 본인부담 일부를 영수증 없이 현금으로 받았다면 그만큼은 중복이 아님(그 금액은 빼야 함).',
          '11월분부터는 (본인) 전표를 넣지 않거나 같이 조정해야 다시 중복되지 않음.',
          '넣기: python -I wehago_journal_entry_axtax.py 이파일 --firm 아이러브안과의원 (미리보기) → \'실제 입력\' 뒤 --apply']:
    nt.append([t])
nt.column_dimensions['A'].width = 120
for s in (ws, e):
    for c in s[1]:
        c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='DDEBF7')
    for row in s.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, int) and c.column > 1:
                c.number_format = '#,##0'
    for L in 'ABCDEFGHI':
        s.column_dimensions[L].width = 18
e.column_dimensions['G'].width = 30
o.move_sheet('입력표', offset=-1); o.move_sheet('안내', offset=-2)
o.save(DST)

# 재검사: 저장본 다시 열어 차대 같음·합 = 월별 합
w2 = openpyxl.load_workbook(DST)
rows = list(w2['입력표'].iter_rows(min_row=2, values_only=True))
cha = sum(r[5] for r in rows if r[2] == '차변'); dae = sum(r[5] for r in rows if r[2] == '대변')
mon = [r for r in w2['월별 대조'].iter_rows(min_row=2, values_only=True) if isinstance(r[0], int) and r[0] <= 10]
assert cha == dae == sum(r[2] + r[6] for r in mon), "재검사 실패"
assert all(r[4] == r[8] == '같음' for r in mon)
print(f"[재검사] 입력표 {len(rows)}줄 차대 같음, 합 = 월별 (본인) 전표 합, 10개월 모두 표 B·G 와 같음 | 금액 자릿수 {len(str(cha))}")
print("저장:", DST)
