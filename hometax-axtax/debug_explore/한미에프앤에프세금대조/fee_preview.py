# -*- coding: utf-8 -*-
"""미리보기만: 12/7 급여 송금 전표 중 송금 = 차인지급액 + 500 인 줄 → 9~11월과 같은 모양(262 미지급비용 차변 = 차인, 831 지급수수료 차변 500 거래처명 '급여' 적요=이름) → 바탕화면 엑셀. 위하고 안 바꿈. 2026-12-18"""
import json, sys, re, os, openpyxl
sys.stdout.reconfigure(encoding="utf-8"); HERE = os.path.dirname(os.path.abspath(__file__))
W = json.load(open(os.path.join(HERE, "pay_20261207.json"), encoding="utf-8"))["people"]
nk = lambda s: re.sub(r"\s|\(.*?\)|º", "", str(s)).upper()
L = [r for r in json.load(open(os.path.join(HERE, "slip_2026.json"), encoding="utf-8")) if r.get("month") == 12 and r["day"] == 7]
FEE = 500
out = []
for r in L:
    if not (str(r["cd_acctit"]).startswith("262") and (r.get("nm_trade") or "").strip() == "급여" and r.get("mn_bungae1")): continue
    n = nk(r["nm_remark"]); w = next((int(v["차인지급액"]) for k, v in W.items() if nk(k) == n), None)
    same = [x for x in L if x["no_acct"] == r["no_acct"]]
    if w is None or int(r["mn_bungae1"]) - w != FEE: continue
    assert not any(str(x["cd_acctit"]).startswith("831") for x in same), f"전표 {r['no_acct']} 에 이미 수수료 줄"
    out.append([f"2026-12-07", int(r["no_acct"]), r["nm_remark"].strip(), int(r["mn_bungae1"]), w, FEE,
                f"262 미지급비용 차변 {int(r['mn_bungae1']):,} → {w:,}", f"831 지급수수료 차변 {FEE} 추가 (거래처명 '급여', 코드 없음, 적요 '{r['nm_remark'].strip()}')"])
out.sort(key=lambda x: x[1])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "미리보기"
ws.append(["한미에프앤에프 12/7 급여 송금 이체수수료 분개 미리보기 — 9~11월 같은 7명과 같은 모양. 보통예금 대변은 그대로(통장 출금액)"])
ws.append(["일자", "전표번호", "이름", "지금 미지급비용 차변", "급여대장 차인지급액", "수수료", "고칠 것 ①", "고칠 것 ②"])
for x in out: ws.append(x)
for r in ws.iter_rows(min_row=3):
    for k in (3, 4, 5): r[k].number_format = "#,##0"
for k, w in zip("ABCDEFGH", (11, 8, 10, 16, 16, 8, 34, 52)): ws.column_dimensions[k].width = w
p = os.path.join(os.path.expanduser("~"), "Desktop", "한미에프앤에프_급여수수료분개_미리보기_20261207.xlsx"); wb.save(p)
assert openpyxl.load_workbook(p).active.max_row - 2 == len(out)
print("수수료 분개 대상", len(out), "전표:", [(x[1], x[2]) for x in out]); print("저장", p)
