# -*- coding: utf-8 -*-
"""아이러브안과 위하고 매출장(매입매출장 전체, 매출) ↔ 수입금액표(의료수입금액 최종 2026) 월별 대조 (2026-12-19, ★엑셀만 읽음).

  python -I sales_check.py 매출장.xlsx 수입금액표.xlsx 결과.xlsx

표 열(행 = 6+월): B 요양본인 C 요양공단 D 환수금 E 본인부담환급 G 의료본인 H 의료공단 I 장애인 K 의료환수 S 카드 T 현금영수증.
매출장: 20.면건 줄은 품명으로, 18.카면 = 카드, 23.현면 = 현금영수증 (합계 칸). 환수금은 전표가 음수라 표 값의 -절댓값과 비교.
"""
import sys, re
from collections import defaultdict
import openpyxl
from openpyxl.styles import PatternFill, Font

SRC, TABLE, DST = sys.argv[1:4]
COLS = [('요양급여(본인)', 'B'), ('요양급여(공단)', 'C'), ('환수금(요양)', 'D'), ('본인부담 환급금', 'E'),
        ('의료급여(본인)', 'G'), ('의료급여(공단)', 'H'), ('장애인의료비', 'I'), ('환수금(의료)', 'K'),
        ('카드', 'S'), ('현금영수증', 'T')]
NEG = {'환수금(요양)', '환수금(의료)'}


def n(v):
    return 0 if v in (None, '') else round(float(str(v).replace(',', '')))


book = defaultdict(int)     # (월, 항목) → 매출장 합
unknown = []
ws = openpyxl.load_workbook(SRC, read_only=True).active
for r in ws.iter_rows(min_row=2, values_only=True):
    if r[0] != '매출' or not re.fullmatch(r'\d{4}-\d{2}-\d{2}', str(r[1] or '')):
        continue
    m, typ, item, acct = int(str(r[1])[5:7]), str(r[12] or ''), str(r[5] or '').strip(), str(r[15] or '')
    if typ.startswith('18'):
        k = '카드'
    elif typ.startswith('23'):
        k = '현금영수증'
    elif item == '환수금':
        k = '환수금(의료)' if '의료보호' in acct else '환수금(요양)'
    elif item in dict(COLS):
        k = item
    else:
        unknown.append((m, typ, item, acct)); continue
    book[(m, k)] += n(r[8])

tb = openpyxl.load_workbook(TABLE, read_only=True, data_only=True)['의료수입금액 최종 2026']
grid = {i: row for i, row in enumerate(tb.iter_rows(min_row=1, max_row=18, values_only=True), 1)}
col = lambda L: openpyxl.utils.column_index_from_string(L) - 1

out = openpyxl.Workbook(); o = out.active; o.title = '매출 대조'
o.append(['월', '항목', '수입금액표', '위하고 매출장', '차이(매출장-표)', '판정'])
bad = []
for m in range(1, 13):
    for k, L in COLS:
        t = n(grid[6 + m][col(L)])
        want = -abs(t) if k in NEG else t
        got = book.get((m, k), 0)
        if t == 0 and got == 0:
            continue
        ok = got == want
        o.append([m, k, want, got, got - want, '같음' if ok else ('표 빈칸' if t == 0 else '다름')])
        if not ok:
            bad.append((m, k, '표 빈칸' if t == 0 else ('전표 없음' if got == 0 else '금액 다름')))
            for c in o[o.max_row]:
                c.fill = PatternFill('solid', fgColor='FFCC99')
for row in o.iter_rows(min_row=2, min_col=3, max_col=5):
    for c in row:
        c.number_format = '#,##0'
for c in o[1]:
    c.font = Font(bold=True)
o.column_dimensions['B'].width = 16
for L in 'CDE':
    o.column_dimensions[L].width = 16
o.auto_filter.ref = o.dimensions
if unknown:
    u = out.create_sheet('분류 못 한 줄')
    u.append(['월', '유형', '품명', '계정'])
    for x in unknown:
        u.append(list(x))
out.save(DST)

# 재검사: 저장본 다시 읽어 줄 수·판정 수 확인
chk = openpyxl.load_workbook(DST, read_only=True).active
rows = list(chk.iter_rows(min_row=2, values_only=True))
assert sum(1 for r in rows if r[5] != '같음') == len(bad), '저장본 판정 수 다름'
print(f'대조 {len(rows)}칸, 같음 {len(rows) - len(bad)}, 다름 {len(bad)}, 분류 못 한 줄 {len(unknown)}')
for m, k, why in bad:
    print(f'  {m}월 {k}: {why}')
print('저장:', DST)
