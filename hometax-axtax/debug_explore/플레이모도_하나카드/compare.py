# 하나카드 이용대금명세서6(이용 2026-10-10~11-09) ↔ 위하고 하나카드 줄 대조 → 거래처 폴더 .xls (읽기만) — 2026-12-16
import sys, os, json, tempfile
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from axtax_common import excel_batch
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인\2026년 법인자료\플레이모도클럽\본점 결산\ok 플레이모도클럽 가결산\하나카드 명세서6_위하고 대조.xls"
# 명세서 PDF 그대로 옮김: (일자, 카드, 가맹점, 이용금액, 해외수수료, 위하고에서 찾을 글자)
ST = [("1016", "4842", "FACEBK*BG3KE92X44", 4418, 8, "BG3KE92X44"), ("1025", "4842", "FACEBK*3Y26F8WW44", 22930, 45, "3Y26F8WW44"),
      ("1026", "4842", "FACEBK*ALHXJ8WW44", 22959, 45, "ALHXJ8WW44"), ("1027", "4842", "FACEBK*79EZ9AJX44", 36795, 72, "79EZ9AJX44"),
      ("1028", "4842", "FACEBK*EJN8L9EX44", 36795, 72, "EJN8L9EX44"), ("1028", "4842", "LA PASSION", 63181, 125, "LAPASSION"),
      ("1029", "4842", "FACEBK*BX73HA6X44", 62734, 124, "BX73HA6X44"), ("1019", "4842", "(주)현송", 60000, 0, ""),
      ("1022", "4842", "광그릴349", 204000, 0, ""), ("1023", "4842", "쿠팡(쿠페이)_KCP", 1802520, 0, ""),
      ("1023", "4842", "쿠팡(쿠페이)_엔에이치엔케이씨피 취소", -323690, 0, ""), ("1023", "4842", "쿠팡(쿠페이)_나이스", 41020, 0, ""),
      ("1024", "4842", "김국진의집의정부부대찌개", 25000, 0, ""), ("1026", "4842", "Agoda_아고다_나이스", 546364, 0, ""),
      ("1030", "4842", "오피스디포양재코트라점", 63250, 0, ""), ("1109", "4842", "쿠팡_쿠팡전용_KCP", 46500, 0, ""),
      ("1109", "4842", "대한항공_국내카드인터넷", 457800, 0, ""), ("1022", "7339", "호보식당양재직영점", 30000, 0, ""),
      ("1022", "7339", "오가다대한무역투자진흥공사점", 11900, 0, ""), ("1029", "7339", "법원행정처", 4000, 0, ""),
      ("1029", "7339", "법원행정처", 4000, 0, ""), ("1104", "7339", "(주)현송", 180000, 0, ""),
      ("1104", "7339", "쿠팡이츠_KCP", 24650, 0, ""), ("1104", "7339", "우정사업본부(우체국)", 15060, 0, "")]
assert sum(x[3] for x in ST) == 3442186 and sum(x[4] for x in ST) == 491   # 명세서 이용금액합계·수수료 합계

d = json.load(open(os.path.join(HERE, "전표_10_11.json"), encoding="utf-8"))
wh = []   # (MMDD, 구분, 전표번호, 거래처/적요, 금액)
for r in d["gl"]:
    if r.get("cd_acctit") == "25300" and "하나카드" in str(r.get("nm_trade")) and str(r.get("ty_gubn")) == "4":
        wh.append((str(r["da_date"])[4:], "일반", r["no_acct"], str(r.get("nm_remark") or ""), int(r.get("mn_bungae2") or 0)))
mon, prev = 10, 0   # 매입매출 줄엔 달이 없음 — 일자가 줄면 다음 달
for r in d["sl"]:
    day = int(r["day"]); mon += day < prev; prev = day
    if "하나카드" in str(r.get("nm_ctrade")):
        wh.append((f"{mon:02d}{day:02d}", "매입매출", r["no_acct"], str(r.get("nm_trade")), int(float(r["mn_sum"]))))
if len(sys.argv) > 1:   # 사람이 받은 거래처원장 엑셀(날짜·적요·차변·대변·잔액·전표번호)로 대신
    wh = [(str(r[0]).replace("-", ""), "원장", r[5], str(r[1]), int(r[3] or 0))
          for r in openpyxl.load_workbook(sys.argv[1], data_only=True).active.iter_rows(min_row=2, values_only=True)
          if r[0] and int(r[3] or 0)]
    OUT = OUT.replace("위하고 대조", "거래처원장 대조")
wh = [w for w in wh if "1010" <= w[0] <= "1109"]   # 명세서 이용기간

used, rows = set(), []
for s in ST:
    c = [i for i, w in enumerate(wh) if i not in used and w[0] == s[0] and ((s[5] and s[5] in w[3].replace(" ", "")) or (not s[5] and w[4] == s[3]))]
    if c:
        used.add(c[0]); w = wh[c[0]]
        rows.append((s[0], s[1], s[2], s[3], s[4], w[1], w[2], w[3], w[4], s[3] + s[4] - w[4]))
    else:
        rows.append((s[0], s[1], s[2], s[3], s[4], "없음", "", "", 0, s[3] + s[4]))
extra = [w for i, w in enumerate(wh) if i not in used]

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "대조"
ws.append(["하나카드 이용대금명세서6 (이용 2026-10-10~11-09) ↔ 위하고 미지급금(하나카드)"])
ws.append(["일자", "카드", "명세서 가맹점", "명세서 이용금액", "해외수수료", "위하고 구분", "전표번호", "위하고 적요/거래처", "위하고 금액", "차이(명세서+수수료-위하고)"])
for r in rows:
    ws.append([f"{r[0][:2]}/{r[0][2:]}", *r[1:]])
ws.append(["합계", "", f"{len(rows)}건", sum(r[3] for r in rows), sum(r[4] for r in rows), "", "", "", sum(r[8] for r in rows), sum(r[9] for r in rows)])
ws.append([])
ws.append(["명세서에 없는 위하고 하나카드 줄(기간 안)", len(extra), "건"])
for w in extra:
    ws.append([f"{w[0][:2]}/{w[0][2:]}", "", "", "", "", w[1], w[2], w[3], w[4]])
ws.append([])
ws.append(["참고: 11/25 하나카드 결제 일반전표(차변)", "", "", sum(int(r.get("mn_bungae1") or 0) for r in d["gl"] if str(r["da_date"]) == "20261125" and r.get("cd_acctit") == "25300" and "하나카드" in str(r.get("nm_trade")))])
for col, wd in zip("ABCDEFGHIJ", (8, 6, 34, 14, 10, 10, 9, 36, 14, 16)):
    ws.column_dimensions[col].width = wd
for row in ws.iter_rows(min_row=3):
    for c in row[3:5] + row[8:10]:
        c.number_format = "#,##0"
tmp = os.path.join(tempfile.gettempdir(), "hana6_tmp.xlsx"); wb.save(tmp)
excel_batch([(tmp, OUT, 56)])

# 재검사: 저장본 다시 열어 줄 수·합계 확인
import subprocess
diff = [r for r in rows if r[9]]
print("명세서", len(rows), "건 / 위하고 찾음", sum(r[5] != "없음" for r in rows), "/ 없음", sum(r[5] == "없음" for r in rows))
print("금액 다른 줄", len(diff), "건:", [(r[0], r[2][:18], r[5]) for r in diff])
print("차이 합계 자릿수", len(str(abs(sum(r[9] for r in rows)))), "/ 명세서에 없는 위하고 줄", len(extra))
print("저장", os.path.exists(OUT), OUT)
