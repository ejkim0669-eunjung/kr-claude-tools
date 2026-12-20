# -*- coding: utf-8 -*-
"""매입 자산·불공제 검토 — 위하고 매입 전자세금계산서 엑셀에 자산·계정·불공제 후보를 색·메모로 표시 (2026-12-17 대진메탈 방식).

  python -I purchase_review_axtax.py "전자세금계산서(매입)_YYYYMMDD.xlsx" --firm 회사명 [--out 경로] [--no-open] [--selftest]

읽는 칸: 일자·Code·거래처·유형·품명·공급가액·…·차변계정 (머리글 이름으로 찾음, 없으면 멈춤).
위하고 매입매출장(전체) 엑셀도 됨(2026-12-19): 전표일자→일자, 사업자(주민)번호→Code(거래처), 54.불공→불공, 계정과목→차변계정,
  매출 줄·중간의 월계/누계 줄은 손대지 않고 그 자리에 둠. 매입이 전부 불공(면세사업자·병의원)이면 불공 판정은 끔.
표시(M 검토구분 · N 검토내용 · O 원래행), 정렬 = 자산 → 자산? → 계정 → 불공 → 불공? → 나머지(원래 순서), 소계·합계 줄은 맨 아래.
색: 노랑 = 자산·자산? / 파랑 = 계정 / 주황 = 불공·불공?.  ★규칙으로 잡는 후보일 뿐 — 실행 뒤 사람이(클로드가) 품명을 한 번 더 본다.
저장: 바탕화면\<회사>_<원본이름>_검토.xlsx, 저장 뒤 원래행 기준으로 원본과 줄마다 대조. 원본 파일은 안 고침. 위하고·홈택스 안 씀.
"""
import os, re, sys, argparse
import openpyxl
from copy import copy
from openpyxl.styles import Font, PatternFill
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from axtax_common import num, Laps

COLS = ('일자', 'Code', '거래처', '유형', '품명', '공급가액', '부가세', '합계', '차변계정')
ORDER = {'자산': 0, '자산?': 1, '계정': 2, '불공': 3, '불공?': 4}
FILL = {'자산': 'FFFF99', '자산?': 'FFFF99', '계정': 'CCE5FF', '불공': 'FFCC99', '불공?': 'FFCC99'}
ASSET_ACCTS = ('기계장치', '비품', '차량운반구', '공구와기구', '공구와 기구', '건물', '구축물', '시설장치',
               '소프트웨어', '건설중인자산', '토지', '의료기기')
LEDGER = {'Code': '계정코드', '전표일자': '일자', '사업자(주민)번호': 'Code', '매입/매출유형': '유형', '계정과목': '차변계정'}
INTERIOR = re.compile(r'인테리어|공사')
REPAIR_LIMIT = 6_000_000        # 법인세법 시행령 31③1: 개별자산별 연 수선비 600만원 미만은 비용
EQUIP = re.compile(r'저울|컴퓨터|노트북|모니터|프린터|복합기|에어컨|냉난방기|냉장고|책상|의자|금고|카메라 설치|CCTV 설치')
REPAIR_WORD = re.compile(r'공사|수리|교체|교환|용접|수선|정비|청소')
DISPOSE = re.compile(r'처분|철거')
GIFT = re.compile(r'선물|상품권|골프|화환|조화|경조|답례')
MEAL = re.compile(r'집밥|식대|식사|도시락|음료|커피|간식|생수|정수기|부식')
FUEL = re.compile(r'경유|휘발유|주유|LPG')
PLATE = re.compile(r'\d{2,3}\s?[가-힣]\s?\d{4}')
SEE_ALSO_FMT = '{}행과 같은 거래처면 합산'


def key(s):
    return re.sub(r'\s', '', str(s or ''))


def classify(rows):
    """rows: [(행번호, {칸이름: 값})] (데이터 줄만) → {행번호: (구분, 메모)}. 앞 규칙이 먼저."""
    out = {}
    exempt = bool(rows) and all(d['유형'] == '불공' for _, d in rows)   # 면세사업자: 불공 표시는 소음

    def put(r, kind, memo):
        if not (exempt and kind.startswith('불공')):
            out.setdefault(r, (kind, memo))

    # 수선비는 거래처(Code)별 한 해 합으로 600만원 판단 — 같은 기계인지는 사람이 확인
    repair = {}
    for r, d in rows:
        if key(d['차변계정']).endswith('수선비'):
            repair.setdefault(d['Code'], []).append((r, num(d['공급가액'])))
    # 같은 품명이 서로 다른 계정
    acct_by_item = {}
    for r, d in rows:
        if key(d['품명']) and key(d['차변계정']) not in ('', '복수거래분개'):   # 매입매출장 복수분개 줄은 계정 비교 안 함
            acct_by_item.setdefault(key(d['품명']), {}).setdefault(key(d['차변계정']), []).append(r)
    has_bulgong_car = any(d['유형'] == '불공' and '차량' in key(d['차변계정']) for _, d in rows)

    for r, d in rows:
        acct, item, kind = key(d['차변계정']), str(d['품명'] or ''), d['유형']
        a = acct.replace('(판)', '').replace('(제)', '')
        if a in [x.replace(' ', '') for x in ASSET_ACCTS]:
            if a == '토지':
                put(r, '불공?', '토지 관련 매입 - 매입세액 불공제 대상, 공제했는지 확인')
            else:
                put(r, '자산', f'{a} 매입 - 부가세 고정자산매입 구분 신고 확인')
        if kind == '불공':
            put(r, '불공', '이미 불공 - 사유 확인(차량이면 승용차인지)')
        if a == '수선비' and d['Code'] in repair:
            lst = repair[d['Code']]
            tot = sum(v for _, v in lst)
            if tot >= REPAIR_LIMIT:
                others = [str(x) for x, _ in lst if x != r]
                memo = '수선비 한 해 합 600만원 이상 - 자본적지출(자산) 검토(시행령31③)'
                if others:
                    memo += ', ' + SEE_ALSO_FMT.format('·'.join(others[:6]) + ('…' if len(others) > 6 else ''))
                put(r, '자산?', memo)
        if DISPOSE.search(item):
            put(r, '자산?', '처분·철거 비용 - 장부에 그 자산 남아 있으면 처분 처리')
        if (EQUIP.search(item) and not REPAIR_WORD.search(item) and not re.search(r'임대|렌탈|리스', item)
                and a != '상품' and a not in ASSET_ACCTS):
            put(r, '계정', '장비 구입으로 보임 - 비품 또는 소모품비(100만원 이하·측정기기 등은 비용 가능, 시행령31④⑥)')
        if a == '상품' and REPAIR_WORD.search(item):
            put(r, '계정', '수리·공사로 보임 - 상품→수선비 검토')
        if a == '소모품비' and REPAIR_WORD.search(item):
            put(r, '계정', '수리·청소로 보임 - 소모품비→수선비 검토')
        if INTERIOR.search(item) and a not in ('상품', '소모품비', '수선비') and a not in ASSET_ACCTS:
            put(r, '자산?', '인테리어·공사 - 비용 계정 아님, 시설장치(자산) 검토')
        accts = acct_by_item.get(key(item), {})
        if len(accts) > 1:
            other = '; '.join(f'{k} {",".join(map(str, v[:4]))}행' for k, v in accts.items() if k != acct)
            put(r, '계정', f'같은 품명 다른 계정 - 지금 {acct}, 다른 줄: {other}')
        if kind != '불공':
            if '접대' in a or '기업업무추진' in a:
                put(r, '불공?', '접대비 - 매입세액 불공제')
            if GIFT.search(item) or (a == '복리후생비' and not MEAL.search(item)):
                put(r, '불공?', '선물 - 거래처 증정이면 접대비·불공제 / 직원이면 공제(1인 10만원 초과 간주공급)')
            if '차량' in a and PLATE.search(item):
                put(r, '불공?', '번호판 있음 - 승용차(비영업용)면 불공제')
            if '차량' in a and FUEL.search(item) and has_bulgong_car:
                put(r, '불공?', '연료 - 트럭·지게차면 공제, 불공 승용차 주유분 섞였으면 그만큼 불공제')
            if re.search(r'토지|측량', item):
                put(r, '불공?', '토지 관련 - 매입세액 불공제 대상인지 확인')
    return out


def read(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    head = [str(c.value or '').strip() for c in ws[1]]
    ledger = '전표일자' in head      # 위하고 매입매출장(전체)
    if ledger:
        head = [LEDGER.get(key(h), h) for h in head]
    miss = [c for c in COLS if c not in head]
    if miss:
        raise SystemExit(f'머리글에 없음: {miss} — 위하고 매입 전자세금계산서 엑셀 또는 매입매출장이 맞는지 확인')
    idx = {c: head.index(c) for c in COLS}
    gubun = head.index('구분') if ledger and '구분' in head else None
    data, tail = [], []
    for r in range(2, ws.max_row + 1):
        v = [c.value for c in ws[r]]
        is_buy = gubun is None or str(v[gubun] or '').strip() == '매입'
        if is_buy and re.fullmatch(r'(\d{4}-)?\d{2}-\d{2}', str(v[idx['일자']] or '').strip()):
            if tail and not ledger:
                raise SystemExit(f'{r}행: 소계·합계 줄 뒤에 일자 줄이 또 있음 — 멈춤')
            d = {c: v[i] for c, i in idx.items()}
            if ledger:
                d['유형'] = re.sub(r'^\d+\.', '', str(d['유형'] or '').strip())
            data.append((r, d))
        elif any(x not in (None, '') for x in v):
            tail.append(r)
    return wb, ws, data, tail


def write(wb, ws, data, tail, marks, dst):
    ncol = ws.max_column
    cM, cN, cO = ncol + 1, ncol + 2, ncol + 3
    for c, t in ((cM, '검토구분'), (cN, '검토내용'), (cO, '원래행')):
        ws.cell(1, c, t).font = Font(bold=True)
    for r, (kind, memo) in marks.items():
        ws.cell(r, cM, kind)
        ws.cell(r, cN, memo)
        for c in range(1, cN + 1):
            ws.cell(r, c).fill = PatternFill('solid', fgColor=FILL[kind])
    rows = [(r, [(c.value, copy(c._style)) for c in ws[r][:cN]]) for r, _ in data]
    rows.sort(key=lambda t: (ORDER.get(marks.get(t[0], ('',))[0], 9), t[0]))
    slots = [r for r, _ in data]     # 데이터 줄 자리에만 다시 씀 — 중간에 낀 월계·매출 줄은 그 자리 그대로
    for new, (old, cells) in zip(slots, rows):
        for c, (v, st) in enumerate(cells, 1):
            cell = ws.cell(new, c)
            cell.value = v          # ws.cell(.., None) 은 빈 값을 안 덮어써서 따로 넣음
            cell._style = st
        ws.cell(new, cO, old)
    for r in tail:       # 소계·합계 줄도 원래행 적어 둠(자리는 그대로)
        ws.cell(r, cO, r)
    L = openpyxl.utils.get_column_letter
    ws.column_dimensions[L(cM)].width = 10
    ws.column_dimensions[L(cN)].width = 80
    ws.auto_filter.ref = f'A1:{L(cO)}{slots[-1] if slots else 1}'
    try:
        wb.save(dst)
    except PermissionError:
        raise SystemExit(f'저장 못 함(엑셀에서 열려 있음): {dst} — 그 창 닫고 다시 실행')
    return ncol


def recheck(src, dst, ncol, marks, slots):
    f = lambda r: tuple(None if v == '' else v for v in r[:ncol])
    a = list(openpyxl.load_workbook(src, read_only=True, data_only=True).active.iter_rows(values_only=True))
    b = list(openpyxl.load_workbook(dst, data_only=True).active.iter_rows(values_only=True))
    ndata, ss = len(slots), set(slots)
    body = [b[s - 1] for s in slots]
    olds = [r[ncol + 2] for r in body]
    ok = (len(a) == len(b) and set(olds) == ss
          and all(f(a[o - 1]) == f(r) for o, r in zip(olds, body))
          and all(f(a[i]) == f(b[i]) for i in range(1, len(a)) if i + 1 not in ss)
          and sum(1 for r in body if r[ncol]) == len(marks))
    if not ok:
        raise SystemExit('재검사 실패 — 저장본이 원본과 다름. 결과 쓰지 말 것')
    print(f'[재검사] 원래행 기준 {ndata}줄 원본과 같음 · 표시 {len(marks)}줄 · 소계/합계 {len(a) - ndata - 1}줄 그대로')


def selftest():
    D = lambda code, typ, item, amt, acct: {'일자': '01-01', 'Code': code, '거래처': 'x', '유형': typ, '품명': item,
                                            '공급가액': amt, '부가세': 0, '합계': 0, '차변계정': acct}
    rows = list(enumerate([
        D('1', '과세', 'A샤시', 1000, '상품'),                    # 2 표시 없음
        D('2', '과세', '파비스', 9e7, '기계장치'),                 # 3 자산
        D('3', '과세', '압축기 수리', 3e6, '(판)수선비'),          # 4 자산? (합 600만 이상)
        D('3', '과세', '실린더 수리', 4e6, '(판)수선비'),          # 5 자산?
        D('4', '과세', '부품 외', 2e5, '(판)수선비'),              # 6 없음
        D('5', '과세', '1t 플래폼 저울', 8e5, '(판)수선비'),       # 7 계정
        D('6', '과세', '절연유교체공사', 1e6, '상품'),             # 8 계정
        D('7', '불공', '28너 7550 수리', 4e5, '(판)차량유지비'),   # 9 불공
        D('8', '과세', '명절 선물세트', 1e6, '(판)복리후생비'),    # 10 불공?
        D('9', '과세', '집밥', 1e6, '(판)복리후생비'),             # 11 없음
        D('10', '과세', '경유', 3e6, '(판)차량유지비'),            # 12 불공? (불공 차량 있음)
        D('11', '과세', '톤백', 2e6, '상품'),                      # 13 계정 (같은 품명 다른 계정)
        D('12', '과세', '톤 백', 1e6, '(판)소모품비'),             # 14 계정
        D('13', '과세', '설비 처분 (프레스)', 9e5, '(판)수선비'),  # 15 자산?
        D('14', '과세', '컴퓨터수리', 2e4, '(판)수선비'),          # 16 없음
    ], 2))
    m = classify(rows)
    want = {3: '자산', 4: '자산?', 5: '자산?', 7: '계정', 8: '계정', 9: '불공', 10: '불공?', 12: '불공?',
            13: '계정', 14: '계정', 15: '자산?'}
    got = {r: k for r, (k, _) in m.items()}
    assert got == want, (got, want)
    ex = classify(list(enumerate([D('1', '불공', '인테리어 공사', 3e6, '지급수수료'), D('2', '불공', '렌즈', 9e6, '의료기기'),
                                  D('3', '불공', '선물', 1e5, '복리후생비')], 2)))   # 면세: 불공 표시 없음
    assert {r: k for r, (k, _) in ex.items()} == {2: '자산?', 3: '자산'}, ex
    print('selftest OK')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx', nargs='?')
    ap.add_argument('--firm')
    ap.add_argument('--out')
    ap.add_argument('--no-open', action='store_true')
    ap.add_argument('--selftest', action='store_true')
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not (a.xlsx and a.firm):
        raise SystemExit('사용: purchase_review_axtax.py 매입엑셀.xlsx --firm 회사명')
    t = Laps()
    wb, ws, data, tail = read(a.xlsx)
    marks = classify(data)
    t.lap('읽기·판정')
    stem = re.sub(r'\s*\(\d+\)$', '', os.path.splitext(os.path.basename(a.xlsx))[0])
    dst = a.out or os.path.join(os.path.expanduser('~'), 'Desktop', f'{a.firm}_{stem}_검토.xlsx')
    ncol = write(wb, ws, data, tail, marks, dst)
    recheck(a.xlsx, dst, ncol, marks, [r for r, _ in data])
    t.lap('저장·재검사')
    names = {r: str(d['품명'] or '') for r, d in data}
    print(f'데이터 {len(data)}줄 중 표시 {len(marks)}줄')
    if data and all(d['유형'] == '불공' for _, d in data):
        print('  매입 전부 불공 — 면세사업자로 보고 불공 판정은 껐음')
    for k in ORDER:
        rs = sorted(r for r, (kk, _) in marks.items() if kk == k)
        if rs:
            print(f'  {k} {len(rs)}줄: ' + ', '.join(f'{r}행 {names[r]}' for r in rs))
    print('저장:', dst)
    print(t)
    if not a.no_open:
        os.startfile(dst)


if __name__ == '__main__':
    main()
