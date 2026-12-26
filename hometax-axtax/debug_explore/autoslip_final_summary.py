# -*- coding: utf-8 -*-
"""자동전표 전송 최종정리(날짜판). python -I debug_explore/autoslip_final_summary.py YYYYMMDD [번호:항목:줄수 …(결과 파일 밖에서 보낸 줄)]
그날 전송결과 txt + 남은줄 xlsx → 자동전표전송_최종정리_YYYYMMDD.xlsx. 위하고에 안 붙음."""
import collections, glob, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
D, day = r"C:\hometax-axtax", sys.argv[1]
sent = collections.defaultdict(collections.Counter)
for f in glob.glob(rf"{D}\자동전표전송_전송결과_{day}_*.txt"):
    for line in open(f, encoding="utf-8"):
        c = line.rstrip("\n").split("\t")
        if len(c) > 7 and c[3] == "결과":
            sent[int(c[0])][re.match(r"\S+", c[7]).group()] += sum(map(int, re.findall(r"가능 (\d+)줄 전송", c[7])))
for m in sys.argv[2:]:
    n, it, v = m.split(":"); sent[int(n)][it] += int(v)
L = list(openpyxl.load_workbook(rf"{D}\자동전표전송_남은줄_{day}.xlsx").active.iter_rows(values_only=True))
ITEMS = L[0][4:]; L = [r for r in L[1:] if isinstance(r[0], int)]
def status(r):
    left, note = sum(v for v in r[4:] if isinstance(v, int)), str(r[3] or "")
    if left or re.search("멈춤|오류|건너뜀", note): return f"남음 {left}줄 / {note}"
    return "끝 — 오늘 전송, 다시 조회 남은 줄 0" if sum(sent[r[0]].values()) else "남은 줄 0·자료 없음"
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "회사별 최종"
ws.append(["번호", "구분", "상호", "최종 상태", "오늘 보낸 줄 합", *[f"오늘 보냄:{i}" for i in ITEMS]])
for r in L:
    ws.append([*r[:3], status(r), sum(sent[r[0]].values()), *[sent[r[0]][i] or None for i in ITEMS]])
    if status(r).startswith("남음"):
        for c in ws[ws.max_row][:4]: c.fill = PatternFill("solid", fgColor="FCE4D6")
for c in ws[1]: c.font = Font(bold=True)
for k, w in zip("ABCDE", (7, 7, 34, 60, 14)): ws.column_dimensions[k].width = w
ws.freeze_panes = "A2"; out = rf"{D}\자동전표전송_최종정리_{day}.xlsx"; wb.save(out)
R = list(openpyxl.load_workbook(out).active.values)[1:]
assert len(R) == len(L) and all(r[2] for r in R) and sum(r[4] for r in R) == sum(sum(c.values()) for c in sent.values()) == sum(v or 0 for r in R for v in r[5:])
print(out, "회사", len(R), "보낸 회사", sum(r[4] > 0 for r in R), "보낸 줄", sum(r[4] for r in R), collections.Counter(r[3][:4] for r in R), [r[0] for r in R if r[3].startswith("남음")])
print({i: sum(sent[n][i] for n in sent) for i in ITEMS})
