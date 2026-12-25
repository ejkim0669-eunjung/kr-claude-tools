# -*- coding: utf-8 -*-
"""매입 자산 의심 발췌 — 담당거래처 전체의 올해 매입 중 비용·상품 등으로 들어갔지만 자산으로 의심되는 줄만 회사별 시트로 (2026-12-24).

  python -I purchase_asset_suspect_axtax.py [--no-open] [--selftest] [--out 파일]

자료: debug_explore\\장부점검\\자료\\*.json 의 매입매출장(wehago_book_check_axtax.py --read 로 받은 것). 위하고 안 씀, 전표 안 고침.
이미 자산 계정(195~249)인 줄은 빼고 요약에 건수만. 플레이모도 제외.
RULES = 품명 규칙(앞 규칙 먼저), PICKS = 품명을 눈으로 보고 정한 줄, DROPS = 규칙에 걸리지만 자산이 아닌 줄.
★새 자료로 다시 돌리면 규칙에 안 걸린 새 줄이 있을 수 있음 — 100만원 이상 줄의 품명을 한 번 더 본다.
"""
import os, re, sys, json, argparse, datetime, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_book_check_axtax as B
from axtax_common import DESKTOP, Laps, num

YEAR = str(datetime.date.today().year)
MIN = 300_000              # 이보다 작은 줄은 안 봄
ONE = 1_000_000            # 법인세법 시행령 31④: 거래단위별 취득가액 100만원 이하 즉시 비용 가능
REPAIR_LIMIT = 6_000_000   # 같은 조 ③: 개별자산별 수선비 연 600만원 미만 비용 가능
HIGH, CHECK, LOW = '높음', '확인', '비용 가능'
FILL = {HIGH: 'FFC7CE', CHECK: 'FFEB9C', LOW: 'E2EFDA', '이미 자산': 'D9D9D9'}
FREE = '컴퓨터·가구·전기기구·공구·측정기기는 금액이 커도 사용한 해에 비용 처리 가능(시행령31⑥)'

SKIP_ACCT = re.compile(r'외주|설계용역|장비사용료|지급임차료|통신비|전력비|수도광열|가스수도|원재료|식재료|식료품|접대|광고선전|도서인쇄')
NOT_ITEM = re.compile(r'임대|렌탈|리스료|유지보수|서브스크립션|호스팅|수리|부품|TONER|이전 ?1|이전설치|용역|검사|점검|교정|청소(?!기)|렌즈|현수막|설치서비스|소모품', re.I)
# (의심정도, 품명 규칙, 검토 자산, 이유)
RULES = [
    (HIGH, r'인테리어|칸막이 ?공사|배관공사|소방공사|내부일부공사|사무실공사', '시설장치', '공사비가 비용 계정에 있음 — 새로 설치·개량이면 자산, 원상회복 수선이면 비용'),
    (HIGH, r'금속검출기|자동포장기|천막공사|천막철거', '기계장치·시설장치', '설비 구입·공사 대금 — 실제 분개에서 자산으로 갔는지 확인'),
    (HIGH, r'S/W 제품|프로그램 구매|업그레이드', '소프트웨어', '프로그램 구입·성능 개선 대금이 비용 계정에 있음'),
    (HIGH, r'유압전동펌프|에어컨|냉난방기|냉장고|음향장비|진동벨|EON208P|측정기|리프트|저울|복합기|D420|씽크대', '비품·기계장치', '장비 구입으로 보임'),
    (HIGH, r'컴퓨터|노트북|모니터|흑백레이저|미들타워|책상|가구|힐티공구|청소기|LED 평판조명|조명기구', '비품·공구와기구', '비품·공구 구입으로 보임. ' + FREE),
]
# (명단번호, 거래처 일부, 품명 일부, 의심정도, 검토 자산, 이유) — 2026-12-24 품명을 보고 정함
PICKS = [
    (5, '한국파워', '', CHECK, '기계장치', '압축기 수리가 여러 건, 한 해 합 600만원 이상 — 같은 압축기면 자본적지출 검토(시행령31②③)'),
    (6, '효성전기', '보상판매', HIGH, '기계장치', '수리가 아니라 펌프 구입(보상판매)으로 보임'),
    (6, '삼성물산', '가설사무실', CHECK, '시설장치', '가설사무실 조성비 — 여러 해 쓰면 자산, 현장 끝나면 없어지면 공사원가'),
    (6, '부흥운송설비', '설비공사', LOW, '시설장치', '설비공사 — 100만원 이하라 비용 가능'),
    (6, '컴퓨터 연구소', '', HIGH, '비품', '컴퓨터 판매처 현금영수증, 품명 없음 — 산 물건 확인. ' + FREE),
    (11, '더스타일', '타일', HIGH, '건물', '신축 건물에 쓴 타일이면 건물 취득원가'),
    (11, '한국중앙경제연구소', '', HIGH, '건물·토지', '개발부담금 용역비 — 신축·개발 관련이면 취득원가'),
    (11, '대지건업', '전기공사', HIGH, '건물', '신축 전기공사면 건물 취득원가(100만원 이하라도 건물에 합산)'),
    (11, '나인건기', '', CHECK, '건물', '신축 현장 장비 사용료면 건물 취득원가'),
    (13, '라인천막', '철거', CHECK, '시설장치', '철거비 — 새 인테리어를 위한 것이면 취득원가, 원상복구면 비용'),
    (45, '다솜청소', '철거', CHECK, '시설장치', '철거비 — 새 인테리어를 위한 것이면 취득원가, 원상복구면 비용'),
    (15, '아리씨엠', '시스템 개발', HIGH, '소프트웨어·개발비', '시스템 개발 용역 — 결과물을 회사가 계속 쓰면 자산'),
    (15, '에스랩', '개발용역', CHECK, '소프트웨어·개발비', '설계용 컴포넌트 개발 용역 — 결과물을 계속 쓰면 자산'),
    (15, '이에스연구소', '프로그램 개발', CHECK, '개발비·소프트웨어', '프로그램 개발비가 경상연구개발비로 나뉘어 있음 — 완성해 계속 쓰면 자산 검토(연구개발비 세액공제와 함께 볼 것)'),
    (15, '넥스기술', '업그레이드', HIGH, '소프트웨어', '프로그램 업그레이드 — 기능 개선이면 자본적지출'),
    (15, '코세코', '측정기', HIGH, '비품', '측정기 구입이 외주용역비에 있음. ' + FREE),
    (15, '우진특허', '', CHECK, '특허권', '특허 착수금·성공보수 — 특허 취득 비용이면 특허권(같은 회사 다른 출원비는 특허권으로 처리돼 있음)'),
    (16, '대명건축', '', CHECK, '시설장치', '건축업체 카드 결제가 복리후생비, 품명 없음 — 공사면 자산'),
    (16, '주예광고', '', CHECK, '비품', '광고업체 카드 결제가 복리후생비, 품명 없음 — 간판이면 비품'),
    (16, '길흥주방', '', CHECK, '비품', '주방기기 업체, 품명 없음 — 팔 물건이면 상품, 쓰는 물건이면 비품'),
    (16, '벨키친', '', CHECK, '비품', '주방 업체로 짐작, 품명 없음 — 산 물건 확인'),
    (16, '대성키친', '', CHECK, '비품', '주방 업체로 짐작, 품명 없음 — 산 물건 확인'),
    (16, '마마엘키친', '', CHECK, '비품', '주방 업체로 짐작, 품명 없음 — 산 물건 확인'),
    (16, '한국도자기', '', CHECK, '비품', '그릇 업체, 품명 없음 — 새 매장을 열며 한꺼번에 산 그릇이면 비품 검토(사업 개시·확장용은 즉시 비용 안 됨), 팔 물건이면 상품'),
    (16, '한국본차이나', '', CHECK, '비품', '그릇 업체, 품명 없음 — 새 매장을 열며 한꺼번에 산 그릇이면 비품 검토(사업 개시·확장용은 즉시 비용 안 됨), 팔 물건이면 상품'),
    (16, '보다커뮤니케이션', '', CHECK, '비품', '광고·디자인 업체로 짐작, 카드 결제가 복리후생비, 품명 없음 — 간판·사인물이면 비품'),
    (17, '클린마스터', '작업', CHECK, '시설장치', '주방·홀 작업 — 설치·공사면 자산, 청소면 비용'),
    (25, '우리금융캐피탈', '자산매각', HIGH, '차량운반구', '리스차를 사들인 대금으로 보임 — 차량유지비 아님'),
    (29, '퍼포먼스27', '공기청정기', CHECK, '비품', '공기청정기 대량 구입 — 직접 쓰면 비품, 분양 경품이면 광고선전비'),
    (29, '아이씨쥐', 'LED영상탑', LOW, '비품', '구입이면 비품, 빌린 것이면 비용. 100만원이라 비용 가능'),
    (29, '디자인시선', '사인물', CHECK, '비품', '사인물 — 계속 쓰는 간판이면 비품(간판은 금액이 커도 사용한 해에 비용 처리 가능, 시행령31⑥), 분양 홍보물이면 광고선전비'),
    (4, '제뉴인글로벌', '작품', LOW, '비품', '작품 구입 — 100만원 이하라 비용 가능'),
    (33, '야호캠핑', '', LOW, '비품', '사무실 인테리어 소모품 — 100만원 이하 비용 가능'),
    (47, '전망법률', '수임료', CHECK, '토지·건설중인자산', '공매 토지 관련 수임료면 토지 취득원가(다른 법무법인 수임료는 건설중인자산에 있음)'),
    (49, '다온에셋', '중개', CHECK, '건물·토지', '사는 쪽 중개보수면 취득원가, 임대 중개면 비용'),
    (70, '평택세관', '조미액탱크', HIGH, '기계장치', '조미액탱크 수입(금액은 세관 과세표준) — 계정 칸이 비어 있어 탱크 대금이 자산에 있는지 확인'),
    (70, '리팩', '포장기', HIGH, '기계장치', '포장기 제작 잔금 — 여러 줄 분개라 실제 계정 확인, 계약금·중도금도 합산'),
    (70, '엔에스마그네트', '봉자석', CHECK, '기계장치', '설비에 다는 자석 — 새로 단 것이면 자산, 교체 소모품이면 비용'),
    (70, '대성냉동', '실외기', CHECK, '비품·시설장치', '실외기 교체 설치 — 새 실외기면 자산'),
    (70, '금호전자', '', CHECK, '비품', '모델명만 있음 — 장비인지 확인'),
    (70, '첨단중공업', '계기판', CHECK, '기계장치', '계기판 — 설비 개량이면 자산, 부품 교체면 비용'),
    (71, '현대자동차', '포터', HIGH, '차량운반구', '화물차 구입 — 계정 칸이 비어 있음'),
    (71, '친환경농업연구센터', '', CHECK, '개발비·무형자산', '비료 등록 시험비 — 등록해서 여러 해 팔 제품이면 자산 검토'),
    (75, '친환경농업연구센터', '', CHECK, '개발비·무형자산', '비료 효과시험비가 상품에 있음 — 상품은 아님, 등록용이면 자산 검토'),
    (71, '발통천국', '휠', CHECK, '차량운반구', '휠이 상품에 있음 — 회사 차에 단 것이면 차량(개량) 또는 차량유지비'),
    (72, '시나브로', '중개', CHECK, '임차권리금·비용', '점포 중개수수료 — 권리금이 있으면 권리금은 자산, 중개료는 비용'),
    (71, '블루강', '중개', CHECK, '건물·토지', '부동산을 산 중개수수료면 취득원가, 임차면 비용'),
    (74, '신한카드', '정산금', CHECK, '차량운반구', '리스차 정산금 — 차를 사들인 것이면 차량, 중도해지 위약금이면 비용'),
    (85, '에이치알엠디', '의료기기', LOW, '의료기기', '의료기기 구입으로 보임 — 100만원 이하라 비용 가능(여러 대를 한 단위로 쓰면 합산)'),
    (85, '메디컬트리', 'Diamond Knife', HIGH, '의료기기', '여러 번 쓰는 수술 기구로 보임'),
]
# 위하고에서 실제 분개를 읽어 확인한 줄: (명단번호, 일자, 전표번호) → (이미 자산인가, 확인 결과) — debug_explore\\한미분개확인
DONE = '이미 자산'
CONFIRMED = {
    (70, '20260119', 50001): (True, '이미 자산 — 선급금을 2/9 전표 50001에서 시설장치로 대체 (2026-12-24 위하고 분개 확인)'),
    (70, '20260126', 50001): (True, '이미 자산 — 선급금을 2/11 전표 50001에서 기계장치로 대체 (2026-12-24 위하고 분개 확인)'),
    (70, '20260209', 50001): (True, '이미 자산 — 시설장치 (1/19 계약금 포함) (2026-12-24 위하고 분개 확인)'),
    (70, '20260211', 50001): (True, '이미 자산 — 기계장치 (1/26 계약금 포함) (2026-12-24 위하고 분개 확인)'),
    (70, '20260320', 50005): (True, '이미 자산 — 이 전표는 부가세만. 탱크 대금은 3/23 일반전표 13번에서 기계장치 (12/23 읽은 원장으로 확인)'),
    (70, '20260630', 50024): (True, '이미 자산 — 기계장치 (계약금·중도금은 건설중인자산에서 대체) (2026-12-24 위하고 분개 확인)'),
    (71, '20260316', 50001): (False, '차 값은 분개에 없음(부가세대급금/미지급금만). 같은 날 현대캐피탈 선수금은 차량운반구, 월 리스료는 차량유지비 — 리스로 보임(짐작). 계약서로 금융/운용리스 확인 필요: 금융리스면 차량운반구·리스부채, 운용리스면 차는 자산 아님·선수금 계정 검토. 부가세 미지급금 지급 전표도 확인 (2026-12-24 위하고 분개 확인)'),
    (25, '20260820', 50002): (False, '실제 분개도 차량유지비/미지급금 — 전액 비용으로 들어가 있음. 같은 금액의 기타보증금이 시산표에 남아 있어 리스보증금과 상계하고 차를 인수한 것으로 보임(짐작). 리스 종료·인수 서류와 자동차등록증(명의·취득일) 확인 뒤 맞으면 차량운반구/기타보증금으로 수정 검토, 업무용승용차 한도(소득세법 33조의2)도 확인 (2026-12-25 위하고 분개 확인)'),
}
DROPS = [(5, '강선인테리어', ''), (15, '투데이건설', '')]
NONAME_DROP = re.compile(r'투어비스|주유소|보험|호텔|더존')   # 품명 없는 카드 줄 중 여행·주유·보험·호텔·위하고 이용료


def is_asset(code):
    c = str(code or '')
    return len(c) == 5 and '19500' <= c <= '24999'


def key(s):
    return re.sub(r'\s', '', str(s or ''))


def buys(d):
    return [s for s in d['sales'] or [] if s.get('ty_col') is None and s['ty_mth'] == 2 and str(s['da_date'])[:4] == YEAR]


def net(rows):
    """취소 세금계산서: 마이너스 줄과 같은 거래처·같은 금액의 플러스 줄을 한 쌍씩 뺀다(재발행분만 남음)."""
    out = list(rows)
    for m in [s for s in rows if num(s['mn_mnam']) < 0]:
        p = next((s for s in out if s['nm_trade'] == m['nm_trade'] and num(s['mn_mnam']) == -num(m['mn_mnam'])), None)
        if p:
            out.remove(p); out.remove(m)
    return out


def judge(no, rows):
    """매입 줄들 → [(줄, 의심정도, 검토 자산, 이유)]"""
    rows = net(rows)
    out = []
    rep = collections.Counter()
    for s in rows:
        if key(s['nm_acctit']).endswith('수선비') and not any(n == no and key(t) in key(s['nm_trade']) and key(i) in key(s['nm_good']) for n, t, i, *_ in PICKS):
            rep[s['nm_trade']] += num(s['mn_mnam'])
    for s in rows:
        amt, item, tr, acct = num(s['mn_mnam']), str(s['nm_good'] or ''), str(s['nm_trade'] or ''), str(s['nm_acctit'] or '')
        has = lambda t, i: key(t) in key(tr) and key(i) in key(item)
        if is_asset(s['cd_acctit']) or abs(amt) < MIN or any(n == no and has(t, i) for n, t, i in DROPS):
            continue
        hit = next(((g, a, w) for n, t, i, g, a, w in PICKS if n == no and has(t, i)), None)
        if not hit and not SKIP_ACCT.search(acct):
            if not NOT_ITEM.search(item) or re.search(r'배관공사|금속검출기', item):
                hit = next(((g, a, w) for g, rx, a, w in RULES if re.search(rx, item)), None)
                if hit and '상품' in acct and not re.search(r'진동벨|EON208P', item):
                    hit = None                       # 상품 = 파는 물건(고철 '카메라' 등)
            if not hit and key(acct).endswith('수선비') and rep[tr] >= REPAIR_LIMIT:
                hit = CHECK, '기계장치', '이 거래처 수선비 한 해 합 600만원 이상 — 같은 설비면 자본적지출 검토(시행령31②③)'
            if (not hit and acct in ('소모품비', '지급수수료') and amt >= ONE and key(item) in ('', key(tr))
                    and s['ty_mth2'] in (57, 58, 61, 62) and not NONAME_DROP.search(tr)):
                hit = CHECK, '비품', '카드·현금영수증 100만원 이상인데 품명 없음 — 산 물건 확인'
        if hit:
            g, a, w = hit
            done = CONFIRMED.get((no, str(s['da_date']), num(s['no_acct'])))
            if done and done[0]:
                out.append((s, DONE, a, w)); continue
            if amt <= ONE and g == HIGH and not re.search(r'취득원가', w):
                g, w = LOW, w + ' / 100만원 이하 — 비용 가능(시행령31④)'
            out.append((s, g, a, w))
    return sorted(out, key=lambda t: ((HIGH, CHECK, LOW, DONE).index(t[1]), str(t[0]['da_date']), t[0]['no_acct'] or 0))


HEAD = ['의심정도', '일자', '전표번호', '거래처', '품명', '유형', '공급가액', '부가세', '합계', '지금 계정', '검토할 자산 계정', '의심 이유', '확인 결과']
WIDTH = [10, 11, 9, 26, 40, 9, 14, 12, 14, 18, 20, 70, 50]


def line(t, no, biz):
    s, g, a, w = t
    if not B.corp(biz):      # 개인사업자 = 소득세법 시행령 67조(즉시상각의 의제)
        for x, y in (('시행령31②③', '소득세법 시행령67②③'), ('시행령31④', '소득세법 시행령67④'), ('시행령31⑥', '소득세법 시행령67⑦')):
            w = w.replace(x, y)
    d = str(s['da_date'])
    acct = f"{s['cd_acctit']} {s['nm_acctit']}" if s['cd_acctit'] else (s['nm_acctit'] or '(계정 칸 빈칸)')
    return [g, f'{d[:4]}-{d[4:6]}-{d[6:]}', s['no_acct'], s['nm_trade'], s['nm_good'], s['nm_mth2'], num(s['mn_mnam']), num(s['mn_vat']), num(s['mn_sum']), acct, a, w, CONFIRMED.get((no, d, num(s['no_acct'])), (0, None))[1]]


def style(ws, hr, widths, moneys):
    th = Side(style='thin', color='BFBFBF')
    for r in ws.iter_rows(min_row=hr, max_col=len(widths)):
        for c in r:
            c.border = Border(th, th, th, th)
            c.alignment = Alignment(vertical='center', wrap_text=True, horizontal='center' if c.row == hr else None)
            if c.row == hr:
                c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='D9E1F2')
            elif c.column in moneys:
                c.number_format = '#,##0'
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(hr + 1, 1)
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f'{hr}:{hr}'


def build(dst):
    wb = openpyxl.Workbook(); sm = wb.active; sm.title = '요약'
    sm.append([f'{YEAR}년 매입 중 자산으로 의심되는 줄 — 회사별 요약']); sm['A1'].font = Font(bold=True, size=14)
    for t in ('자료: 위하고 매입매출장(장부점검 때 받은 것, 읽은 날 참고). 이미 자산 계정인 줄은 뺐고 건수만 적음. 일반전표로 넣은 매입은 들어 있지 않음.',
              f'의심정도: {HIGH} = 자산으로 볼 근거가 품명에 있음 / {CHECK} = 증빙을 봐야 정해짐 / {LOW} = 자산 성격이지만 100만원 이하라 비용 처리도 가능. 규칙과 품명으로 고른 후보이며 확정 아님.',
              "'지금 계정'은 매입매출장 계정 칸 — '복수거래분개'·빈칸은 위하고에서 실제 분개를 확인. 30만원 미만 줄과 취소로 상쇄된 세금계산서 쌍은 뺌.",
              "100만원 이하라도 사업 개시·확장용 자산이면 즉시 비용 처리가 안 됨(법인세법 시행령31④2호·소득세법 시행령67④2호). '확인 결과'는 위하고에서 실제 분개를 읽은 줄만 적음, 나머지는 아직 확인 전."):
        sm.append([t])
    sm.append([])
    sm.append(['번호', '상호', '읽은 날', f'{YEAR} 매입 줄', '이미 자산 계정', '의심 줄', HIGH, CHECK, LOW, '의심 공급가액 합', '비고'])
    want, seen = {}, {}
    for no, sfx, name, biz, f in B.entries(B.load_targets(None)):
        if '플레이모도' in name:
            sm.append([f'{no}{sfx}', name] + [None] * 8 + ['제외']); continue
        d = json.load(open(f, encoding='utf-8')) if f else None
        if not d or d['sales'] is None:
            sm.append([f'{no}{sfx}', name, d and d['read'][:10]] + [None] * 7 + ['매입매출장 자료 없음 — 확인 못 함']); continue
        rows = buys(d)
        sig = biz, json.dumps(rows, sort_keys=True)
        if rows and sig in seen:
            sm.append([f'{no}{sfx}', name, d['read'][:10], len(rows)] + [None] * 6 + [f'{seen[sig]}번과 같은 회사·같은 자료 — 거기에 적음']); continue
        seen[sig] = f'{no}{sfx}'
        L = judge(no, rows); c = collections.Counter(t[1] for t in L)
        sm.append([f'{no}{sfx}', name, d['read'][:10], len(rows), sum(is_asset(s['cd_acctit']) for s in rows), len(L) - c[DONE], c[HIGH], c[CHECK], c[LOW],
                   sum(num(t[0]['mn_mnam']) for t in L if t[1] != DONE), (f'분개 확인해 이미 자산 {c[DONE]}줄은 의심에서 뺌(시트엔 회색)' if c[DONE] else None) if rows else f'{YEAR}년 매입 없음'])
        if not L:
            continue
        short = re.sub(r'주식회사|유한회사|[(（][주재][)）]|㈜|[(（].*|[\[\]:*?/\\]', '', name).strip()
        title = f'{no}{sfx}.{short}'[:31]
        ws = wb.create_sheet(title)
        ws.append([f'{name} — {YEAR}년 매입 중 자산 의심 {len(L) - c[DONE]}줄' + (f' (+ 확인해 보니 이미 자산 {c[DONE]}줄)' if c[DONE] else '')]); ws['A1'].font = Font(bold=True, size=13)
        ws.append(HEAD)
        want[title] = [line(t, no, biz) for t in L]
        for r in want[title]:
            ws.append(r); ws.cell(ws.max_row, 1).fill = PatternFill('solid', fgColor=FILL[r[0]])
        ws.auto_filter.ref = f'A2:M{ws.max_row}'
        last = ws.max_row
        ws.append(['합계(이미 자산 포함)' if c[DONE] else '합계'] + [None] * 5 + [f'=SUBTOTAL(9,{x}3:{x}{last})' for x in 'GHI'] + [None] * 4)
        style(ws, 2, WIDTH, (7, 8, 9))
        for x in ws[ws.max_row]:
            x.font = Font(bold=True)
        cell = sm.cell(sm.max_row, 2); cell.hyperlink = f"#'{title}'!A1"; cell.font = Font(color='0563C1', underline='single')
    style(sm, 7, [8, 40, 12, 12, 14, 9, 8, 8, 10, 18, 44], (4, 10))
    try:
        wb.save(dst)
    except PermissionError:
        raise SystemExit(f'저장 못 함(엑셀에서 열려 있음): {dst} — 닫고 다시 실행')
    return want


def recheck(dst, want):
    """저장본을 다시 열어 원자료(json) 줄과 대조"""
    wb = openpyxl.load_workbook(dst)
    assert wb.sheetnames[1:] == list(want), '시트 이름 다름'
    src = {}
    for no, sfx, name, biz, f in B.entries(B.load_targets(None)):
        if f:
            src[f'{no}{sfx}'] = collections.Counter((f"{str(s['da_date'])[:4]}-{str(s['da_date'])[4:6]}-{str(s['da_date'])[6:]}", s['no_acct'], s['nm_trade'], num(s['mn_mnam']), num(s['mn_vat']))
                                                    for s in buys(json.load(open(f, encoding='utf-8'))))
    n = 0
    for title, rows in want.items():
        got = [[c.value for c in r] for r in wb[title].iter_rows(min_row=3, max_row=2 + len(rows))]
        assert [[x or None for x in r] for r in got] == [[x or None for x in r] for r in rows], title
        left = collections.Counter((r[1], r[2], r[3], r[6] or 0, r[7] or 0) for r in got) - src[title.split('.')[0]]
        assert not left, (title, '원자료에 없는 줄', left)
        n += len(got)
    print(f'[재검사] 시트 {len(want)}개 · {n}줄 모두 원자료(매입매출장)와 같음')


def selftest():
    D = lambda tr, item, amt, acct='소모품비', code='83000', t2=51: dict(nm_trade=tr, nm_good=item, mn_mnam=amt, nm_acctit=acct, cd_acctit=code, ty_mth2=t2, da_date='20260101', no_acct=1)
    rows = [D('가', '컴퓨터 외', 2e6), D('나', '컴퓨터', 5e5), D('다', '에어컨', 2e6, '비품', '21200'), D('라', '복합기 렌탈료', 2e6),
            D('마', '펌프 교체', 4e6, '(판)수선비', '82000'), D('마', '모터 교체', 3e6, '(판)수선비', '82000'), D('바', '바', 2e6, t2=57),
            D('사', '카메라 900', 5e6, '상품', '14600'), D('아', '책상', 2e5), D('자', '자', 2e6),
            D('카', '청소기', 2e6), D('차', '에어컨', 3e6), D('차', '에어컨', -3e6)]
    assert [(t[0]['nm_trade'], t[1]) for t in judge(0, rows)] == [('가', HIGH), ('카', HIGH), ('마', CHECK), ('마', CHECK), ('바', CHECK), ('나', LOW)]
    print('selftest OK')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--no-open', action='store_true'); ap.add_argument('--selftest', action='store_true'); ap.add_argument('--out', help='저장할 파일(기본 바탕화면 오늘 날짜)')
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    t = Laps()
    dst = a.out or os.path.join(DESKTOP, f'매입_자산의심_회사별_{datetime.date.today():%Y%m%d}.xlsx')
    want = build(dst); t.lap('판정·저장')
    recheck(dst, want); t.lap('재검사')
    c = collections.Counter(r[0] for L in want.values() for r in L)
    print(f'회사 {len(want)}곳 · {sum(c.values())}줄 ·', dict(c)); print('저장:', dst); print(t)
    if not a.no_open:
        os.startfile(dst)


if __name__ == '__main__':
    main()
