# 입력표(바탕화면, 날짜순) → 위하고 일반전표 엑셀올리기 파일 .xls (칸: 월 일 구분 계정코드 계정과목 거래처코드 거래처 적요 차변 대변, 화면 미리보기 머리글 순서)
import sys, os, openpyxl
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from dohwa_payroll_upload_axtax import excel_convert
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
SRC = os.path.join(DESK, "에이블투앤티포_경조사비_입력표_20261211.xlsx")
D = os.path.dirname(os.path.abspath(__file__))
TMP = os.path.join(D, "업로드_임시.xlsx"); OUT = os.path.join(DESK, "에이블투앤티포_경조사비_업로드_20261211.xls")
src = [r for r in openpyxl.load_workbook(SRC)["입력표"].iter_rows(min_row=2, values_only=True) if r[0]]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
ws.append(["월", "일", "구분", "계정코드", "계정과목", "거래처코드", "거래처", "적요", "차변", "대변"])
for s in src:
    y, m, d = s[1].split("-")
    cha = s[2] == "차변"
    # 2026-12-11 사용자: 접대비 줄 거래처=적요와 같게, 미지급금 줄 거래처=이태희(코드 없음 → 이름만 반영)
    ws.append([int(m), int(d), 3 if cha else 4, s[3], s[4], None, s[6] if cha else "이태희", s[6], s[5] if cha else 0, 0 if cha else s[5]])
wb.save(TMP)
if os.path.exists(OUT): os.remove(OUT)
excel_convert(TMP, OUT, 56)
os.remove(TMP)
# 재검사: xls 를 다시 xlsx 로 읽어 입력표와 줄마다 대조
CHK = os.path.join(D, "재검사_임시.xlsx"); excel_convert(OUT, CHK, 51)
got = list(openpyxl.load_workbook(CHK).active.iter_rows(min_row=2, values_only=True)); os.remove(CHK)
assert len(got) == len(src) == 40, len(got)
for g, s in zip(got, src):
    y, m, d = s[1].split("-")
    assert (int(g[0]), int(g[1]), int(g[2]), str(g[3]), g[7]) == (int(m), int(d), 3 if s[2] == "차변" else 4, s[3], s[6]), (g, s)
    assert int(g[8] or 0) + int(g[9] or 0) == s[5]
    assert g[6] == (s[6] if s[2] == "차변" else "이태희"), g
assert sum(int(g[8] or 0) for g in got) == sum(int(g[9] or 0) for g in got) == 200000 * 20
print("저장·재검사 통과:", OUT, "줄", len(got))
