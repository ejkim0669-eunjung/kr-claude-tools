# -*- coding: utf-8 -*-
"""아이러브안과의원(개인 의원) 2026 결산 — 사업장 요청자료 엑셀(금액 없음). 엑셀만 만듦, 위하고 안 읽음.
settlement_prep 의 요청자료는 법인 기준(법인차량·주식변동)이라 의원용으로 따로(2026-12-19).
python -I ilove_request.py [월]   → 바탕화면\\안과검토한 엑셀자료\\아이러브안과의원_결산요청자료_YYYYMMDD.xlsx"""
import sys, os, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
N = int(sys.argv[1]) if len(sys.argv) > 1 else 10
OUTDIR = os.path.join(os.path.expanduser("~"), "Desktop", "안과검토한 엑셀자료")
REQ = [  # (구분, 요청 내용, 참고)
    ("자료", "12월 31일 기준 의약품·의료소모품(렌즈 등) 재고 실사표", f"{N}월 결산은 2025년 말 재고로 우선 반영함"),
    ("자료", "12월 급여대장(급여·상여)", "12월분 인건비 반영"),
    ("자료", "11·12월 진료분 건강보험·의료급여 청구·지급(예정) 내역", "공단 지급 전 수입 반영"),
    ("자료", "퇴직연금 가입 여부(DC/DB)와 2026년 납입내역", "퇴직급여 추계액은 받음"),
    ("자료", "대출 잔액증명서(12월 31일)·2026년 이자 상환내역", "단기·장기 차입금, 12월 이자"),
    ("자료", "정기예금·적금 잔액증명서(12월 31일)·이자소득 원천징수 내역", "은행에서 발급"),
    ("자료", "보험증권(화재·배상책임·자동차 등, 2026년 가입·갱신분)", "보험기간이 보이는 증권"),
    ("자료", "업무용 차량 운행기록부·업무전용자동차보험 증권(2026년)", "차량유지비 있음"),
    ("자료", "2026년 기부금 영수증", ""),
    ("자료", "임대차계약서 — 2026년에 새로 쓰거나 바뀐 것", "지급임차료가 지난해보다 늘어남"),
    ("자료", "11·12월에 새로 산 의료장비·인테리어 계약서", "고정자산 등록용"),
    ("자료", "2026년 직원 입사·퇴사 명단", "고용 세액공제 계산용"),
    ("확인", "원장님·이사님 카드 사용분 — 병원과 상관없는 개인 사용이 맞는지", "개인 사용이면 경비에서 뺌"),
    ("확인", "'잡비'로 처리된 지출이 무엇인지", "지난해엔 없던 계정"),
    ("확인", "과태료·가산세로 보이는 납부 3건 — 무엇인지(주정차 등)", ""),
    ("확인", "2026년에 받은 정부 지원금(고용지원금 등)이 있는지", "지난해엔 있었음"),
]

def main():
    path = os.path.join(OUTDIR, f"아이러브안과의원_결산요청자료_{datetime.date.today():%Y%m%d}.xlsx")
    if os.path.exists(path): path = path[:-5] + f"_{datetime.datetime.now():%H%M}.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "사업장 요청자료"
    ws.append(["아이러브안과의원 2026년 결산 — 요청 자료"]); ws["A1"].font = Font(bold=True, size=13)
    ws.append([f"요청일 {datetime.date.today():%Y-%m-%d} · 준비되는 대로 보내 주세요"])
    ws.append(["번호", "구분", "요청 내용", "참고", "받음"])
    for c in ws[3]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7"); c.alignment = Alignment(horizontal="center")
    for i, (k, t, h) in enumerate(REQ, 1): ws.append([i, k, t, h, ""])
    for c, w in zip("ABCDE", (6, 7, 62, 34, 8)): ws.column_dimensions[c].width = w
    for row in ws.iter_rows(min_row=4):
        for c in row: c.alignment = Alignment(wrap_text=True, vertical="center")
    wb.save(path)
    # 재검사: 다시 열어 줄 수·내용 대조
    b = openpyxl.load_workbook(path).active
    got = [(b.cell(r, 2).value, b.cell(r, 3).value, b.cell(r, 4).value or "") for r in range(4, b.max_row + 1)]
    assert got == REQ, "저장본이 요청 목록과 다름"
    print(f"[재검사] 통과 {len(got)}줄 (자료 {sum(k == '자료' for k, *_ in REQ)} · 확인 {sum(k == '확인' for k, *_ in REQ)})")
    print("저장:", path)

if __name__ == "__main__":
    main()
