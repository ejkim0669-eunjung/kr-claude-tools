"""카드분개 차변계정 대조 (읽기만) — 위하고 신용카드(국세청)매입 내려받은 엑셀.

대상 파일 줄마다 차변계정을, 지난 분기 파일들(기준)에서 같은 사업자번호가 쓴 차변계정과 비교한다.
  기준계정 = 그 사업자번호가 기준에서 가장 많이 쓴 계정.
  같음 / 기준소수(쓴 적은 있으나 최다 아님) / 다름 / 새거래처
  '(판)'은 떼고 비교(2025년 파일은 (판) 없이, 2026년은 섞여 있어 표기 차이로 봄).
대상 안에서 같은 사업자번호에 계정이 여럿이면 '대상안여럿' 칸에 적는다.

python -I card_debit_check_axtax.py "대상.xlsx" [--firm 큐플러스] [--base 기준1.xlsx 기준2.xlsx ...] [--selftest]
--base 생략 = 바탕화면\\1. 김은정 거래처\\1.법인\\(--years 기본 2025,2026)* 아래 '<firm>*신용카드(매입)*.xlsx' 전부(대상 빼고).
'미추천' 계정 줄은 기준에 안 넣음.
결과 = 바탕화면\\<firm>_카드차변대조_<대상 파일 날짜>_YYYYMMDD.xlsx (저장 뒤 재검사). 원본은 안 건드림.
"""
import argparse, collections, datetime, glob, os, re, sys, time
import openpyxl
from openpyxl.styles import PatternFill

DESK = os.path.join(os.path.expanduser('~'), 'Desktop')
ROOT = os.path.join(DESK, '1. 김은정 거래처', '1.법인')
ACC_NAMES = ('차변계정', '계정과목')   # 파일마다 머리글이 다름(2026-01 파일은 '계정과목')
NAME_COLS = ('거래처', '품명')
SKIP_ACC = ('미추천',)   # 위하고가 계정을 못 정한 줄 — 기준에 안 넣음
YELLOW = PatternFill('solid', fgColor='FFFF00')


def bare(acc):
    return acc.replace('(판)', '').strip()


def read_file(path):
    """첫 시트의 줄들 → [dict]. 머리글 이름으로 칸을 찾는다."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h).strip() if h is not None else '' for h in next(it)]
    col = {h: i for i, h in enumerate(head) if h}
    acc = next((col[n] for n in ACC_NAMES if n in col), None)
    if acc is None or '사업자등록번호' not in col:
        wb.close()
        return head, None
    name = next((col[n] for n in NAME_COLS if n in col), None)
    rows = []
    for r in it:
        if not r or all(v is None for v in r):
            continue
        g = lambda i: '' if i is None or i >= len(r) or r[i] is None else str(r[i]).strip()
        rows.append({'raw': list(r), 'biz': g(col['사업자등록번호']).replace('-', ''),
                     'name': g(name), 'acc': g(acc)})
    wb.close()
    return head, rows


def build_base(rows_list):
    base = collections.defaultdict(collections.Counter)
    for rows in rows_list:
        for r in rows:
            if r['biz'] and r['acc'] and r['acc'] not in SKIP_ACC:
                base[r['biz']][bare(r['acc'])] += 1
    return base


def judge(acc, cnt):
    """cnt = 기준에서 그 사업자번호의 계정별 건수. → (결과, 기준계정 글)"""
    if not cnt:
        return '새거래처', ''
    top = cnt.most_common()
    txt = ', '.join(f'{a}({n})' for a, n in top)
    acc = bare(acc)
    if acc == top[0][0]:
        return '같음', txt
    if acc in cnt:
        return '기준소수', txt   # 기준에 쓴 적은 있으나 가장 많이 쓴 계정은 아님
    return '다름', txt


def selftest():
    c = collections.Counter
    assert judge('(판)소모품비', c()) == ('새거래처', '')
    # 기준(cnt)은 build_base 가 (판)을 뗀 이름으로 셈
    assert build_base([[{'biz': '1', 'acc': '(판)소모품비'}, {'biz': '1', 'acc': '소모품비'},
                        {'biz': '1', 'acc': '미추천'}]])['1'] == c({'소모품비': 2})
    assert judge('(판)소모품비', c({'소모품비': 3}))[0] == '같음'
    assert judge('(판)복리후생비', c({'소모품비': 3}))[0] == '다름'
    assert judge('수선비', c({'소모품비': 3, '수선비': 1}))[0] == '기준소수'
    assert judge('도서인쇄비', c({'소모품비': 3, '수선비': 1}))[0] == '다름'
    print('selftest 통과')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('target', nargs='?')
    ap.add_argument('--firm', default='큐플러스')
    ap.add_argument('--base', nargs='*')
    ap.add_argument('--years', default='2025,2026', help='기준 폴더 연도(1.법인 아래 그 연도로 시작하는 폴더만)')
    ap.add_argument('--selftest', action='store_true')
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.target:
        sys.exit('대상 파일을 주세요')
    t0 = time.time()
    target = os.path.abspath(a.target)
    # 2023·2024년 파일엔 위하고 기본 추천(접대비 등)이 고쳐지지 않은 채 남아 있어 기본은 2025·2026만
    yrs = tuple(a.years.split(','))
    bases = a.base or [f for f in glob.glob(os.path.join(ROOT, '**', f'{a.firm}*신용카드(매입)*.xlsx'), recursive=True)
                       if os.path.abspath(f) != target and not os.path.basename(f).startswith('~$')
                       and os.path.relpath(f, ROOT).startswith(yrs)]
    head, trows = read_file(target)
    if trows is None:
        sys.exit(f'대상에 차변계정/사업자등록번호 칸이 없음: {head}')
    base_rows, seen = [], set()
    for f in bases:
        k = (os.path.basename(f), os.path.getsize(f))
        if k in seen:   # 같은 파일이 두 폴더에 있으면 한 번만
            continue
        seen.add(k)
        h, rows = read_file(f)
        if rows is None:
            print(f'[기준 건너뜀] 칸 없음: {os.path.basename(f)}')
            continue
        base_rows.append(rows)
        print(f'[기준] {os.path.basename(f)} {len(rows)}줄')
    if not base_rows:
        sys.exit('기준 파일이 없음 — 멈춤')
    base = build_base(base_rows)

    inner = collections.defaultdict(collections.Counter)
    for r in trows:
        if r['biz'] and r['acc']:
            inner[r['biz']][bare(r['acc'])] += 1

    out = openpyxl.Workbook()
    ws = out.active
    ws.title = '대조'
    ws.append(['결과', '기준계정(건수)', '대상안여럿'] + head)
    diff = out.create_sheet('다름만')
    diff.append(['결과', '기준계정(건수)', '대상안여럿'] + head)
    tally = collections.Counter()
    results = []
    for r in trows:
        if not r['acc'] or not r['biz']:
            res, txt = '빈칸', ''
        else:
            res, txt = judge(r['acc'], base.get(r['biz']))
        inn = inner.get(r['biz'], {})
        many = ', '.join(f'{k}({n})' for k, n in inn.items()) if len(inn) > 1 else ''
        tally[res] += 1
        results.append(res)
        line = [res, txt, many] + r['raw'][:len(head)]
        ws.append(line)
        if res != '같음' or many:
            diff.append(line)
            if res in ('다름', '기준소수'):
                diff.cell(diff.max_row, 1).fill = YELLOW
    sm = out.create_sheet('요약', 0)
    sm.append(['대상', target])
    sm.append(['기준 파일 수', len(base_rows)])
    sm.append(['기준 거래처 수', len(base)])
    for k in ('같음', '기준소수', '다름', '새거래처', '빈칸'):
        sm.append([k, tally[k]])
    sm.append(['대상안 계정 여럿 거래처', sum(1 for v in inner.values() if len(v) > 1)])
    for w in (ws, diff):
        w.freeze_panes = 'A2'
        w.column_dimensions['B'].width = 30
        w.column_dimensions['C'].width = 30
    # 대상 이름을 넣음 — 같은 날 다른 분기 파일을 돌리면 덮어쓰던 것(2026-12-11)
    stem = re.sub(r'[^0-9]', '', os.path.splitext(os.path.basename(target))[0])[-8:] or 'x'
    dst = os.path.join(DESK, f'{a.firm}_카드차변대조_{stem}_{datetime.date.today():%Y%m%d}.xlsx')
    out.save(dst)

    # 저장 뒤 재검사: 줄 수·결과 칸·차변계정 칸이 원본과 같은지
    chk = openpyxl.load_workbook(dst, read_only=True)
    got = list(chk['대조'].iter_rows(min_row=2, values_only=True))
    acc_i = 3 + next(i for i, h in enumerate(head) if h in ACC_NAMES)
    bad = len(got) != len(trows) or any(
        g[0] != res or str(g[acc_i] or '').strip() != r['acc'] for g, res, r in zip(got, results, trows))
    chk.close()
    print(f'[대상] {os.path.basename(target)} {len(trows)}줄, 기준 거래처 {len(base)}곳')
    print('[결과] ' + ' / '.join(f'{k} {tally[k]}' for k in ('같음', '기준소수', '다름', '새거래처', '빈칸')))
    print(f'[대상안 계정 여럿] {sum(1 for v in inner.values() if len(v) > 1)}곳')
    print(f'[재검사] {"다름 — 확인필요" if bad else "같음"}')
    print(f'[저장] {dst}')
    print(f'[시간] {time.time() - t0:.0f}초')


if __name__ == '__main__':
    main()
