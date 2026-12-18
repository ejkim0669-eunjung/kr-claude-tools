# 공단 납부내역(csv 3개) ↔ 위하고 2026 일반전표 예수금 — 읽기만, 엑셀로 저장 (2026-12-16)
import json, sys, csv, collections, openpyxl
sys.stdout.reconfigure(encoding="utf-8")
R = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)
dr = lambda r: str(r["ty_gubn"]) in ("1", "3")
TR = {"건강": "건강보험", "연금": "국민연금", "고용": "고용보험"}
edi = collections.defaultdict(lambda: [0, ""])   # (보험, 보험료월) → [총보험료, 납부일]
for f, k in (("건강", "건강"), ("연금", "연금"), ("고용", "고용")):
    for a in csv.DictReader(open(f"납부내역_{f}.csv", encoding="utf-8")):
        e = edi[(k, a["보험료월"])]; e[0] += int(a["총보험료"]); e[1] = a["납부일"]
pay = collections.defaultdict(int)   # 급여 예수(대변) 월별
card = collections.defaultdict(list) # 예수금 차변(자동이체·창구) 날짜별
for r in R:
    if r["cd_acctit"] != "25400" or r.get("nm_trade") not in TR.values(): continue
    if not dr(r): pay[(r["nm_trade"], str(r["da_date"])[:6])] += amt(r)
    else: card[(r["nm_trade"], str(r["da_date"]))].append((r["no_acct"], amt(r), r.get("nm_remark")))
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "대조"
ws.append(["보험", "보험료월", "공단 납부액(연체금 포함)", "납부일", "위하고 예수금 차변(그 날)", "전표번호", "차이(위하고−공단)", "비율", "급여 예수(근로자 몫, 그 달 급여)", "공단−근로자몫(회사·대표 몫)", "판정"])
n = collections.Counter()
for k in ("건강", "연금", "고용"):
    for m in range(1, 13):
        ym = f"2026-{m:02d}"; tot, d = edi.get((k, ym), [0, ""])
        if not d and not tot: continue
        c = card.get((TR[k], d.replace("-", "")), []) if d else []
        cs = sum(x[1] for x in c); p = pay.get((TR[k], f"2026{m:02d}"), 0)
        if not d: v = "미납(12월분)"
        elif not c: v = "위하고 전표 없음"
        elif abs(cs - round(tot * 1.008)) <= 2: v = "카드수수료 0.8% 포함 전액이 예수금"
        else: v = "금액 안 맞음 — 확인"
        n[v] += 1
        ws.append([k, ym, tot, d, cs or None, ",".join(x[0] for x in c), (cs - tot) if c else None, round(cs / tot, 4) if c and tot else None, p, tot - p, v])
for col in "CEGIJ":
    for c in ws[col][1:]: c.number_format = "#,##0"
for col, w in zip("ABCDEFGHIJK", (6, 9, 18, 11, 18, 8, 14, 8, 20, 20, 32)): ws.column_dimensions[col].width = w
out = "예수금대조_2026.xlsx"; wb.save(out)
print(dict(n)); print("저장", out)
# 다른 날짜에 있는 예수금 차변(납부일과 안 맞는 것)
used = {(TR[k], v[1].replace("-", "")) for (k, _), v in edi.items() if v[1]}
print("납부일 밖 예수금 차변:", [(t, d, [x[0] for x in v], [len(str(x[1])) for x in v], [x[2] for x in v]) for (t, d), v in card.items() if (t, d) not in used])
