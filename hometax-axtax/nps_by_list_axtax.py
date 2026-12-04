# -*- coding: utf-8 -*-
"""One-off: run nps_edi_axtax.main() over the 사회보험 조회명단.xlsx targets (국민연금 칸이 빈 줄).
Skips workplaces already saved today, except the most recent one (it may have been cut off)."""
import sys, os, re, glob, datetime
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
import nps_edi_axtax as m

LIST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "사회보험 조회명단.xlsx")  # 다음 작업 명단은 이 파일을 바꿔 끼운다
key = lambda s: str(s).replace(" ", "")

ws = openpyxl.load_workbook(LIST, data_only=True).active
targets = []
for r in ws.iter_rows(min_row=2, values_only=True):
    if not r[1] or r[3] is not None:  # 국민연금 칸에 표시(X 등) = 제외
        continue
    name, biz = str(r[1]).strip(), re.sub(r"\D", "", str(r[2] or ""))
    hit = [f for f in m.FIRMS if key(name) in key(f["name"]) or key(f["name"]) in key(name)]
    if len(hit) == 1:
        targets.append(hit[0])
    elif len(hit) == 0 and len(biz) == 10:
        # shortcut: 사업장관리번호 = 사업자번호+'0' 은 짐작, switch_firm 이 전환 결과를 대조해 틀리면 실패로 남김
        targets.append({"sym": "", "bplc": biz + "0", "name": name})
    else:
        print(f"SKIP 대조 불가 (일치 {len(hit)}건)")

today = datetime.datetime.now().replace(hour=0, minute=0, second=0).timestamp()
done = {}
for f in targets:
    files = [p for p in glob.glob(os.path.join(m.SAVE_BASE, f["name"], "국민연금_2차최종결정내역_*.pdf"))
             if os.path.getmtime(p) >= today]
    if files:
        done[f["name"]] = max(map(os.path.getmtime, files))
if done:
    done.pop(max(done, key=done.get))  # redo the last one, it may be incomplete
m.FIRMS = [f for f in targets if f["name"] not in done]
print(f"명단 대상 {len(targets)} / 오늘 이미 저장 {len(done)} / 이번 실행 {len(m.FIRMS)}", flush=True)
m.main()
