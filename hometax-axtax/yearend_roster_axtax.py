"""명령: "연말정산 지급명세서로 명단" (2026-12-15 사용자 지정)
2026귀속 연말정산 및 지급명세서.xlsx 시트(=거래처)마다 소득 종류별 '합계' 줄 인원을 읽어
거래처명·사업자번호·인원 명단 엑셀을 만든다. 읽기만 한다(원본 엑셀은 건드리지 않음).
사업자번호는 김은정 담당거래처.xlsx 에서 상호로 맞춘다(후보가 하나일 때만, 아니면 빈칸+비고).
사용: python -I yearend_roster_axtax.py [--out 파일.xlsx]
"""
import argparse, re, sys
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill

sys.stdout.reconfigure(encoding="utf-8")
SRC = r"C:\Users\admin\Desktop\1. 김은정 거래처\4.연말정산\2026년 귀속 연말정산\2026귀속 연말정산 및 지급명세서.xlsx"
BOOK = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx"
OUT = r"C:\Users\admin\Desktop\연말정산 지급명세서 명단.xlsx"
NOT_FIRM = {"양식", "Sheet13"}  # 회사가 아닌 시트 (wehago_efile_axtax 와 같음)
# 블록 머리글(왼쪽 2열, 오른쪽 9열) → 명단 칸 이름. 인원은 머리글 칸 바로 아래 '인원' 열.
BLOCKS = [("근로소득", "근로", "중도퇴사"), ("일용직", "일용", "퇴직"), ("사업소득", "사업", "기타·이자·배당")]


def norm(s): return re.sub(r"\([^)]*\)|주식회사|유한회사|재단법인|사단법인|\s|㈜", "", str(s or ""))
def digits(s): return re.sub(r"\D", "", str(s or ""))
def num(v):
    try: return int(float(v or 0))
    except (TypeError, ValueError): return 0


def read_counts(rows):
    """시트 줄들 → ({칸이름: 합계 줄 인원}, [합계≠월별합 메모]). 머리글을 못 찾으면 ValueError."""
    out, notes = {}, []
    for head, left, right in BLOCKS:
        h = next((i for i, r in enumerate(rows) if len(r) > 2 and r[2] == head), None)
        if h is None:
            raise ValueError(f"'{head}' 머리글 없음")
        t = next((i for i in range(h + 2, len(rows)) if str(rows[i][1] or "").strip() == "합계"), None)
        if t is None:
            raise ValueError(f"'{head}' 아래 합계 줄 없음")
        for name, col in ((left, 2), (right, 9)):
            out[name] = num(rows[t][col])
            # 합계 줄은 시트 값 그대로 두고, 월 번호(1~12) 줄 합과 다르면 비고에 남긴다(수식 어긋남 대비)
            m = sum(num(rows[i][col]) for i in range(h + 2, t) if isinstance(rows[i][1], (int, float)) and 1 <= rows[i][1] <= 12)
            if m != out[name]:
                notes.append(f"{name} 합계 {out[name]}≠월별합 {m}")
    return out, notes


def biz_of(sh, book):  # wehago_efile_axtax.biz_of 와 같은 규칙: 정확히 → 포함, 하나일 때만
    hit = [b for n, b in book if n == norm(sh)] or [b for n, b in book if n and (norm(sh) in n or n in norm(sh))]
    return (hit[0], "") if len(set(hit)) == 1 else ("", f"사업자번호 후보 {len(set(hit))}개")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    ws = openpyxl.load_workbook(BOOK, data_only=True, read_only=True).active
    book = [(norm(r[2]), digits(r[3])) for r in ws.iter_rows(min_row=2, values_only=True) if len(digits(r[3])) == 10]
    wb = openpyxl.load_workbook(SRC, data_only=True, read_only=True)
    read_counts(list(wb["양식"].iter_rows(values_only=True)))  # 자체 점검: 양식 구조가 바뀌면 여기서 멈춤
    cols = [c for _, l, r in BLOCKS for c in (l, r)]
    out = openpyxl.Workbook(); o = out.active; o.title = "명단"
    o.append(["번호", "거래처명", "사업자번호"] + cols + ["비고"])
    n_err = n_nobiz = n_mis = 0
    for k, sn in enumerate([s for s in wb.sheetnames if s not in NOT_FIRM], 1):
        biz, note = biz_of(sn, book)
        n_nobiz += not biz
        try:
            c, mis = read_counts(list(wb[sn].iter_rows(values_only=True)))
            vals = [c[x] or None for x in cols]  # 0은 빈칸 (사용자 지정 2026-12-15, 헷갈림)
            if mis:
                note, n_mis = " / ".join([note] * bool(note) + mis), n_mis + 1
        except ValueError as e:
            vals, note, n_err = [""] * len(cols), f"{note} 읽기 실패: {e}".strip(), n_err + 1
        if biz: biz = f"{biz[:3]}-{biz[3:5]}-{biz[5:]}"
        o.append([k, sn, biz] + vals + [note])
    for cell in o[1]:
        cell.font, cell.fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
    for col, w in zip("ABCDEFGHIJ", (6, 28, 15, 8, 9, 8, 8, 8, 14, 24)):
        o.column_dimensions[col].width = w
    o.freeze_panes = "A2"
    out.save(a.out)
    # 저장 뒤 재검사: 다시 열어 줄 수·시트 이름이 원본과 같은지
    chk = openpyxl.load_workbook(a.out, read_only=True).active
    names = [r[1] for r in chk.iter_rows(min_row=2, values_only=True)]
    assert names == [s for s in wb.sheetnames if s not in NOT_FIRM], "저장본 거래처 목록이 원본 시트와 다름"
    print(f"거래처 {len(names)}곳 저장: {a.out}")
    print(f"사업자번호 못 맞춘 곳 {n_nobiz}곳 · 인원 읽기 실패 {n_err}곳 · 합계≠월별합 {n_mis}곳 (비고 칸 참고)")


if __name__ == "__main__":
    main()
