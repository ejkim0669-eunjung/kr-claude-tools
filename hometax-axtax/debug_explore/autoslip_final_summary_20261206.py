# 자동전표 전송 최종정리(2026-12-06 한 번 쓴 것, 기록용). 오늘 전송결과_*_HHMM.txt 보낸 줄 + 남은줄_YYYYMMDD.xlsx 상태 → 최종정리_YYYYMMDD.xlsx.
# 다음 신고기: 날짜·MANUAL(결과 파일 밖에서 보낸 줄)·retry/특수 번호를 그 회기에 맞게 바꿔 쓴다. 전체정리 xlsx(sumdry.py 산출) 대신 남은줄 xlsx 를 base 로 써도 됨.
import re, glob, collections, openpyxl, datetime
from openpyxl.styles import PatternFill, Font
D = r"C:\hometax-axtax"
ITEMS = ["전자세금계산서매출", "전자세금계산서매입", "전자계산서매출", "전자계산서매입", "통장", "신용카드매출", "신용카드(국세청)매입", "신용카드(카드사)매입", "현금영수증매출", "현금영수증매입"]
sent = collections.defaultdict(lambda: collections.Counter()); names = {}; src = collections.defaultdict(set)
for f in sorted(glob.glob(D + r"\자동전표전송_전송결과_20261206*.txt")):
    for line in open(f, encoding="utf-8"):
        c = line.rstrip("\n").split("\t")
        if len(c) < 8 or c[3] != "결과": continue
        n, msg = int(c[0]), c[7]; names[n] = (c[1], c[2])
        if msg.startswith("통장"):
            v = sum(int(x) for x in re.findall(r"가능 (\d+)줄 전송", msg))
            if v: sent[n]["통장"] += v; src[n].add(f[-8:-4])
            continue
        it = next((i for i in ITEMS if msg.startswith(i)), None)
        if not it: continue
        m = re.search(r"(?:확정가능 (\d+)줄 전송|가능 (\d+)줄 전송)", msg)
        if m:
            sent[n][it] += int(m.group(1) or m.group(2)); src[n].add(f[-8:-4])
# 결과 파일 밖에서(추적 스크립트·덮인 파일) 보낸 것 — 작업 중 출력에서 확인한 줄 수
MANUAL = [(76, "현금영수증매출", 1471), (76, "현금영수증매입", 29), (75, "현금영수증매입", 7), (29, "신용카드(카드사)매입", 13), (18, "현금영수증매출", 22)]
for n, it, v in MANUAL:
    if sent[n][it] == 0: sent[n][it] += v; src[n].add("출력")
wb0 = openpyxl.load_workbook(D + r"\자동전표전송_전체정리_20261206.xlsx")
ws0 = wb0["회사별 남은 줄"]
base = {r[0]: r for r in ws0.iter_rows(min_row=2, values_only=True) if isinstance(r[0], int)}
retry = set(map(int, open(r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\rows.txt").read().split()))
L = {r[0]: r for r in openpyxl.load_workbook(D + r"\자동전표전송_남은줄_20261206.xlsx").active.iter_rows(min_row=2, values_only=True) if isinstance(r[0], int)}
import sys; sys.path.insert(0, D); import wehago_autoslip_send_axtax as w
# 상호 = 명단 C열(전체정리 xlsx 의 상호 칸은 비어 있었음, 12-06 사용자 지적). 명단 i번 = 시트 i+1행, 87번(제외)도 명단에서
LIST_NM = {i: str(r[2] or "").strip() for i, r in enumerate(openpyxl.load_workbook(w.LIST, data_only=True, read_only=True).worksheets[0].iter_rows(min_row=2, values_only=True), 1)}
def status(n, r):
    if n == 87: return "제외: 기수 확인 뒤 그대로 두기(사용자 12-06)"
    if n == 29: return "끝 — 중복전표 2줄(10-14) 사람이 직접 처리(12-06), 다시 조회 남은 줄 0·중복 0"
    if n not in L: return "확인필요: 오후 전체 조회에 없음"
    l = L[n]; left = sum(v for v in l[4:] if isinstance(v, int))
    if left or "멈춤" in str(l[3] or "") or "오류" in str(l[3] or ""): return f"남음 {left}줄 / {l[3] or ''}"
    if sum(sent[n].values()): return "끝 — 오늘 전송, 오후 전체 다시 조회 남은 줄 0"
    if l[3] == "자료 없음": return "자료 없음(오후 전체 조회)"
    return "남은 줄 0(오후 전체 조회)"
def status_old(n, r):
    if n == 87: return "제외: 기수 확인 뒤 그대로 두기(사용자 12-06)"
    if n == 29: return "끝 — 중복전표 2줄(10-14) 사람이 직접 처리(12-06), 다시 조회 남은 줄 0·중복 0"
    if n in retry or n in (68, 69): return "끝 — 전송 뒤 다시 조회 남은 줄 0"
    if n == 48: return "자료 없음(줄1 회사)"
    if r[3] == "자료 없음": return "자료 없음(오전 조회)"
    return r[3] or "남은 줄 0(오전 조회)"
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "회사별 최종"
ws.append(["번호", "구분", "상호", "최종 상태", "오늘 보낸 줄 합"] + [f"오늘 보냄:{i}" for i in ITEMS])
y = PatternFill("solid", fgColor="FFFF00"); g = PatternFill("solid", fgColor="FCE4D6")
tot = collections.Counter()
for n in sorted(base):
    r = base[n]; st = status(n, r)
    row = [n, r[1], LIST_NM.get(n) or r[2], st, sum(sent[n].values())] + [sent[n][i] or "" for i in ITEMS]
    ws.append(row)
    for i in ITEMS: tot[i] += sent[n][i]
    if "+ 사람" in st or st.startswith(("남음", "확인필요")):
        for c in ws[ws.max_row][:4]: c.fill = g
ws.append([]); ws.append(["합계", "", "", "", sum(tot.values())] + [tot[i] for i in ITEMS])
for c in ws[1]: c.font = Font(bold=True)
w3 = wb.create_sheet("설명")
for t in ["2026-12-06 기준 자동전표 전송 최종 정리. 기간 법인 10월~·개인 7월~(76번 2/26~), 2025년분은 손대지 않음. 제외: 한미식품·대광건화·87번(12-06부터).",
          "'오늘 보냄' = 12-06 전송결과 파일(_HHMM) + 작업 중 출력에서 확인한 줄(76·75·29·18번 일부). 12-04~05 전송분은 결과 파일이 덮여 빠짐.",
          "상태는 12-06 오후 86곳 전체 미리보기(자동전표전송_남은줄_20261206.xlsx, 24번은 멈춤 뒤 다시 조회) 기준. '끝' = 오늘 보낸 뒤 남은 줄 0, '자료 없음' = 기간 안 자료 없음.",
          "주황 = 사람이 처리할 곳(12-06 오후 29번 처리 뒤 없음)."]:
    w3.append([t])
out = D + r"\자동전표전송_최종정리_20261206.xlsx"
try:
    wb.save(out)
except PermissionError:  # 엑셀로 열려 있으면 다른 이름(사람이 닫은 뒤 오늘 이름으로 바꿈)
    out = out.replace(".xlsx", f"_{datetime.datetime.now():%H%M}.xlsx"); wb.save(out)
chk = openpyxl.load_workbook(out)["회사별 최종"]
rs = [r for r in chk.iter_rows(min_row=2, values_only=True) if isinstance(r[0], int)]
assert len(rs) == len(base) and sum(r[4] for r in rs) == sum(tot.values())
print("저장", out, "회사", len(rs))
print("오늘 보낸 줄", {i: tot[i] for i in ITEMS if tot[i]}, "합", sum(tot.values()), "보낸 회사", sum(1 for r in rs if r[4]))
print("상태", collections.Counter(r[3].split(" —")[0].split("(")[0] for r in rs))
