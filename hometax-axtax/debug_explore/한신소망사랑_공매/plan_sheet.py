# 한신소망사랑 공매취득 분개안 엑셀(위하고 현재 줄 + PDF 서류 + 고칠 안) — 2026-12-10
import json, os, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "한신소망사랑_공매취득_분개안_20261210.xlsx")
R = json.load(open(os.path.join(HERE, "일반전표_2026.json"), encoding="utf-8"))
DOCS = [  # PDF 쪽, 날짜, 내용, 금액, 성격
    (3, "2026-05-13", "매각대금 중 보증금 영수증(캠코)", 21415700, "토지·건물 매입가"),
    (4, "2026-06-12", "매각대금 중 잔대금 영수증(캠코)", 198584300, "토지·건물 매입가"),
    (5, "2026-06-16", "취득세", 26400000, "취득부대비용"),
    (5, "2026-06-16", "지방교육세(취득세분)", 879990, "취득부대비용"),
    (5, "2026-06-16", "농어촌특별세", 945240, "취득부대비용"),
    (5, "2026-06-16", "등록면허세(말소 9건)", 60000, "취득부대비용"),
    (5, "2026-06-16", "지방교육세(등록면허세분)", 12000, "취득부대비용"),
    (6, "2026-06-16", "국민주택채권 즉시매도 본인부담액", 1855038, "취득부대비용"),
    (7, "2026-06-15", "등기신청수수료(현금)", 76000, "취득부대비용"),
    (8, "2026-06-16", "등기우편 2건(법인카드, 이미 통신비)", 13480, "통신비 그대로"),
]
wb = Workbook()
ws = wb.active; ws.title = "서류내역"
ws.append(["PDF쪽", "날짜", "내용", "금액", "성격"])
for d in DOCS: ws.append(list(d))
ws.append([None, None, "합계(우편 빼고)", sum(d[3] for d in DOCS[:-1])])
ws2 = wb.create_sheet("위하고현재")
ws2.append(["월", "일", "전표", "구분", "계정코드", "계정", "차변", "대변", "거래처", "적요"])
for r in R:
    if r["month"] in (4, 5, 6, "04", "05", "06") and (str(r["cd_acctit"]) == "20100" or (r["month"] in (6, "06") and r["day"] in (12, 16, "12", "16") and str(r["no_acct"]) in ("1", "3"))):
        ws2.append([r["month"], r["day"], r["no_acct"], r["ty_gubn"], r["cd_acctit"], r["nm_acctit"], int(r["mn_bungae1"] or 0), int(r["mn_bungae2"] or 0), r.get("nm_trade"), r.get("nm_remark")])
ws3 = wb.create_sheet("고칠안_6월16일_전표1")
ws3.append(["구분", "계정코드", "계정", "금액", "적요", "비고"])
fix = [("차변", "20100", "토지", 26400000, "취득세", "지금과 같음"),
       ("차변", "20100", "토지", 879990 + 945240, "지방교육세·농특세(취득세분)", "4,000,000 줄을 나눔"),
       ("차변", "20100", "토지", 72000, "말소 등록면허세·지방교육세", "〃"),
       ("차변", "20100", "토지", 1855038, "국민주택채권 매도손실", "〃"),
       ("차변", "20100", "토지", 76000, "등기신청수수료(6/15 현금)", "〃"),
       ("차변", "?", "확인필요", 30400000 - 30228268, "서류 없는 남은 돈", "사람이 정함(현금/가지급금 등)"),
       ("대변", "10300", "보통예금", 30400000, "취득세 등", "지금과 같음")]
y = PatternFill("solid", fgColor="FFFF00")
for f in fix:
    ws3.append(list(f))
    if f[2] == "확인필요":
        for c in ws3[ws3.max_row]: c.fill = y
for w in (ws, ws2, ws3):
    for c in w[1]: c.font = Font(bold=True)
    for col in "ABCDEFGHIJ": w.column_dimensions[col].width = 18
    for row in w.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, int) and c.value > 999: c.number_format = "#,##0"
wb.save(OUT)
# 저장 뒤 재검사
wb2 = load_workbook(OUT)
s = wb2["서류내역"]; tot = sum(r[3] for r in s.iter_rows(min_row=2, max_row=len(DOCS), values_only=True))
assert tot == 220000000 + 28225230 + 72000 + 1855038 + 76000, tot
f = wb2["고칠안_6월16일_전표1"]; cha = sum(r[3] for r in f.iter_rows(min_row=2, values_only=True) if r[0] == "차변"); dae = sum(r[3] for r in f.iter_rows(min_row=2, values_only=True) if r[0] == "대변")
assert cha == dae, (cha, dae)
print("저장·재검사 통과", OUT)
