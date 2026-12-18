# -*- coding: utf-8 -*-
"""입출금확인 — 위하고 거래처원장 엑셀 → 거래처에 보낼 출금확인·입금확인 엑셀 (2026-12-17 트레이드콤 방식).

  python -I bank_confirm_sheet_axtax.py 원장.xlsx --firm 회사명 [--out 경로] [--selftest]

원장 줄(날짜 있는 줄만, 월계·누계 뺌): 차변 = 출금, 대변 = 입금.
시트: 맨 위 안내 문구 → 빈 줄 → 표(날짜·적요·금액·확인칸·세금계산서/인적사항칸·비고(저희 추측)).
줄은 적요에서 은행 이름을 뺀 이름순 → 날짜순. 확인칸 두 개는 노란 빈칸(거래처가 채움).
저장: 바탕화면\<회사> 출금확인|입금확인|입출금확인_YYYYMMDD.xlsx, 저장 뒤 줄 수·합계 재검사.
읽기·엑셀 쓰기만 — 위하고·홈택스 안 씀.
"""
import os, re, sys, argparse, datetime, unicodedata
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from axtax_common import num

# shortcut: 앞에 붙는 은행 이름 목록, 새 은행 글자가 보이면 더한다
BANKS = ('국민', '기업', '신한', '금고', '농협', '하나', '우리', '카뱅', '토스', '부산', '대구', '광주',
         '경남', '수협', '씨티', '새마을', '우체국', '케이')
# (적요에 들어 있는 글자, 비고 추측) — 앞에서부터 처음 맞는 것
GUESS = [('국세', '세금 납부?'), ('지방세', '지방세 납부?'), ('건강보험', '4대보험?'), ('국민연금', '4대보험?'),
         ('근로복지', '4대보험?'), ('렌트', '차량 렌트비?'), ('닷네임', '도메인·호스팅 비용?'),
         ('카드', '카드대금?'), ('이자', '이자?')]
NOTES = {
    '출금': ['※ 작성 부탁드립니다',
            '1. 출금확인 칸에 출금 내용(무엇에 대한 지급인지)을 적어 주세요.',
            '2. 매입세금계산서를 받아야 하는 곳은 E칸에 거래처 상호와 사업자등록번호, 세금계산서 작성일을 적어 주세요.',
            '3. 인건비인 경우 E칸에 인적사항(성명, 주민등록번호 또는 외국인등록번호, 주소)과 근무 형태(정규·일용·프리랜서)를 적어 주세요.',
            '   외국인은 여권 또는 외국인등록증 사본을 함께 보내 주시면 됩니다.'],
    '입금': ['※ 작성 부탁드립니다',
            '1. 입금확인 칸에 입금 내용(매출·대여금·보증금·환불 등)을 적어 주세요.',
            '2. 매출이면 E칸에 거래처 상호와 사업자등록번호, 세금계산서 발행 여부를 적어 주세요.'],
}
HEAD = {'출금': ['날짜', '적요', '차변', '출금확인', '세금계산서 받을 곳 / 인건비 인적사항', '비고(저희 추측)'],
        '입금': ['날짜', '적요', '대변', '입금확인', '세금계산서 발행 / 거래처 사항', '비고(저희 추측)']}


def norm(s):
    return unicodedata.normalize('NFKC', str(s or '')).replace(' ', '')


def name_key(memo):
    s = norm(memo)
    for b in BANKS:
        if s.startswith(b) and len(s) > len(b):
            return s[len(b):]
    return s


def guess(memo, kind):
    s = norm(memo)
    for k, v in GUESS:
        if k in s:
            return v
    if re.search(r'[가-힣]{2,}(시|군|구)(\(|$)', s):
        return '지방세 납부?'
    if kind == '출금' and re.fullmatch(r'[A-Za-z.\-()]{3,}', name_key(memo)):
        return '인건비(외국인)?'
    return ''


def read_ledger(path):
    ws = openpyxl.load_workbook(path, data_only=True).active
    head = [norm(v) for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    for need in ('날짜', '적요', '차변', '대변'):
        if need not in head:
            sys.exit(f'[멈춤] 원장 머리줄에 {need} 칸이 없습니다: {head}')
    ci = {k: head.index(k) for k in ('날짜', '적요', '차변', '대변')}
    out = {'출금': [], '입금': []}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r[ci['날짜']]:
            continue  # 월계·누계·빈 줄
        d, c = num(r[ci['차변']]) or 0, num(r[ci['대변']]) or 0
        if d and c:
            sys.exit(f'[멈춤] 차변·대변이 둘 다 있는 줄: {r[ci["날짜"]]}')
        if d:
            out['출금'].append((r[ci['날짜']], r[ci['적요']], d))
        elif c:
            out['입금'].append((r[ci['날짜']], r[ci['적요']], c))
    return out


def write_sheet(ws, kind, rows):
    thin = Side(style='thin', color='999999'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
    hd = PatternFill('solid', fgColor='DDEBF7'); ye = PatternFill('solid', fgColor='FFF2CC')
    notes = NOTES[kind]
    for i, t in enumerate(notes, 1):
        c = ws.cell(i, 1, t)
        c.font = Font(bold=True, color='C00000') if i == 1 else Font()
    h = len(notes) + 2
    rows = sorted(rows, key=lambda r: (name_key(r[1]), str(r[0])))
    for j, v in enumerate(HEAD[kind], 1):
        c = ws.cell(h, j, v); c.font = Font(bold=True); c.fill = hd
        c.alignment = Alignment(horizontal='center'); c.border = B
    for i, (dt, memo, amt) in enumerate(rows, h + 1):
        for j, v in enumerate([dt, memo, amt, '', '', guess(memo, kind)], 1):
            c = ws.cell(i, j, v); c.border = B
            if j in (4, 5):
                c.fill = ye
        ws.cell(i, 3).number_format = '#,##0'
    t = h + len(rows) + 1
    ws.cell(t, 2, '합계').font = Font(bold=True)
    ws.cell(t, 3, f'=SUM(C{h + 1}:C{t - 1})').number_format = '#,##0'
    for j in range(1, 7):
        ws.cell(t, j).border = B
    for k, w in zip('ABCDEF', (7, 28, 12, 22, 40, 20)):
        ws.column_dimensions[k].width = w
    ws.freeze_panes = f'A{h + 1}'
    return h


def build(src, firm, out=None):
    data = read_ledger(src)
    kinds = [k for k in ('출금', '입금') if data[k]]
    if not kinds:
        sys.exit('[멈춤] 원장에 거래 줄이 없습니다.')
    label = '입출금확인' if len(kinds) == 2 else kinds[0] + '확인'
    out = out or os.path.join(os.path.expanduser('~'), 'Desktop',
                              f'{firm} {label}_{datetime.date.today():%Y%m%d}.xlsx')
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    heads = {k: write_sheet(wb.create_sheet(k + '확인'), k, data[k]) for k in kinds}
    wb.save(out)
    # 재검사: 다시 열어 줄 수·금액 합이 원장과 같은지
    chk = openpyxl.load_workbook(out)
    for k in kinds:
        ws, h = chk[k + '확인'], heads[k]
        amts = [ws.cell(i, 3).value for i in range(h + 1, h + 1 + len(data[k]))]
        ok = len(amts) == len(data[k]) and sum(amts) == sum(r[2] for r in data[k]) \
            and ws.cell(h + 1 + len(data[k]), 2).value == '합계'
        n_guess = sum(1 for i in range(h + 1, h + 1 + len(data[k])) if ws.cell(i, 6).value)
        print(f'[{k}] {len(amts)}줄 · 합계 {len(str(sum(amts)))}자리 · 원장과 {"같음" if ok else "★다름"} · 추측 {n_guess}줄')
        if not ok:
            sys.exit('[멈춤] 재검사 다름 — 파일을 보내지 마세요.')
    print('저장:', out)
    return out


def selftest():
    import tempfile
    d = tempfile.mkdtemp()
    src = os.path.join(d, 'l.xlsx'); wb = openpyxl.Workbook(); ws = wb.active
    ws.append(['날짜', '적요', '차변', '대변', '잔액', '전표번호'])
    for r in [('12-05', '기업김율리아', '300', '0'), ('', '[ 월     계 ]', '300', '0'), ('12-01', '김율리아', '200', '0'),
              ('11-03', 'ＫＩＭ　ＲＥＧＩ', '100', '0'), ('12-05', '국민국세－유한회사', '50', '0'),
              ('11-10', '기업충남아산시（유한', '40', '0'), ('11-11', '입금처', '0', '70')]:
        ws.append(list(r) + ['', ''])
    wb.save(src)
    out = build(src, '시험', os.path.join(d, 'o.xlsx'))
    t = openpyxl.load_workbook(out)
    o = t['출금확인']; h = len(NOTES['출금']) + 2
    memos = [o.cell(i, 2).value for i in range(h + 1, h + 6)]
    assert memos == ['ＫＩＭ　ＲＥＧＩ', '국민국세－유한회사', '김율리아', '기업김율리아', '기업충남아산시（유한'], memos
    assert [o.cell(i, 6).value or '' for i in range(h + 1, h + 6)] == ['인건비(외국인)?', '세금 납부?', '', '', '지방세 납부?']
    assert t['입금확인'].cell(len(NOTES['입금']) + 3, 3).value == 70
    assert os.path.basename(out) == 'o.xlsx'
    print('selftest OK')


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('ledger', nargs='?')
    ap.add_argument('--firm')
    ap.add_argument('--out')
    ap.add_argument('--selftest', action='store_true')
    a = ap.parse_args()
    if a.selftest:
        selftest()
    elif not (a.ledger and a.firm):
        ap.error('원장.xlsx 와 --firm 회사명 을 주세요')
    else:
        build(a.ledger, a.firm, a.out)
