# 아이러브안과 4대보험 납부 전표 나눔 미리보기(읽기만) — 2026-12-16
# 납부 전표(차 25400 예수금 전액 / 대 10100 신한카드)를 → 차 25400 근로자 몫(그 달 급여 예수) + 회사·원장 몫 비용 + 연체금 81700 + 카드수수료 83100 로
import json, sys, csv, collections, openpyxl
from openpyxl.styles import PatternFill
sys.stdout.reconfigure(encoding="utf-8")
R = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)
dr = lambda r: str(r["ty_gubn"]) in ("1", "3")
TR = {"건강": "건강보험", "연금": "국민연금", "고용": "고용보험"}
EXP = {"건강": ("81100", "복리후생비"), "연금": ("81700", "세금과공과금"), "고용": ("82100", "보험료")}
RATIO = {"건강": (0.40, 0.75), "연금": (0.48, 0.52), "고용": (0.50, 0.70)}   # 회사·원장 몫 / 공단 보험료 — 벗어나면 확인필요
edi = {}
for k in TR:
    for a in csv.DictReader(open(f"납부내역_{k}.csv", encoding="utf-8")):
        if not a["납부일"]: continue
        e = edi.setdefault((k, a["보험료월"]), [0, 0, a["납부일"].replace("-", "")]); e[0] += int(a["보험료"]); e[1] += int(a["연체금"])
pay = collections.defaultdict(int)
slips = collections.defaultdict(list)
for r in R:
    if r["cd_acctit"] == "25400" and r.get("nm_trade") in list(TR.values()) + ["근로복지공단"]:
        if dr(r): slips[(r["nm_trade"], str(r["da_date"]))].append(r)
        else: pay[(r["nm_trade"], str(r["da_date"])[:6])] += amt(r)
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "미리보기"
ws.append(["판정", "전표일", "번호", "보험", "보험료월", "지금(예수금 차변)", "→ 25400 예수금(근로자)", "→ 비용 계정", "→ 비용(회사·원장)", "→ 81700 연체금", "→ 83100 카드수수료", "나눈 합 = 지금?", "회사·원장 비율", "사유"])
used = set(); cnt = collections.Counter()
done = {(str(r["da_date"]), str(r["no_acct"])) for r in R if r["cd_acctit"] == "83100" and r.get("nm_remark") == "카드수수료"}   # 이미 나눈 전표(fix.py 가 넣은 수수료 줄)
for (k, ym), (E, L, d) in sorted(edi.items(), key=lambda x: (x[1][2], x[0][0])):
    ss = slips.get((TR[k], d), []); used.add((TR[k], d))
    P = pay.get((TR[k], ym.replace("-", "")), 0)
    if len(ss) != 1:
        cnt["확인필요"] += 1; ws.append(["확인필요", d, ",".join(s["no_acct"] for s in ss), k, ym, sum(map(amt, ss)) or None, None, None, None, None, None, None, None, "위하고 납부 전표 없음" if not ss else "전표 2개 이상"]); continue
    if (d, str(ss[0]["no_acct"])) in done:
        cnt["완료"] += 1; ws.append(["완료", d, ss[0]["no_acct"], k, ym, amt(ss[0]), None, None, None, None, None, None, None, "이미 나눔"]); continue
    s = ss[0]; card = amt(s); fee = card - E - L; ex = E - P; why = []
    if not (0.007 <= fee / (E + L) <= 0.009): why.append(f"카드수수료 비율 {fee/(E+L):.4f}")
    lo, hi = RATIO[k]
    if P <= 0 or not (lo <= ex / E <= hi): why.append(f"회사·원장 비율 {ex/E:.3f}")
    v = "확인필요" if why else "나눔"; cnt[v] += 1
    ws.append([v, d, s["no_acct"], k, ym, card, P, f"{EXP[k][0]} {EXP[k][1]}", ex, L or None, fee, P + ex + L + fee == card, round(ex / E, 3), "; ".join(why)])
for (t, d), ss in sorted(slips.items(), key=lambda x: x[0][1]):
    if (t, d) in used: continue
    for s in ss:
        if t == "근로복지공단":
            v, why = "계정만", "산재가 예수금 → 82100 보험료(다른 달처럼)"
        else:
            v, why = "확인필요", "2025년 12월분(2026 납부내역 밖)" if d == "20260112" else "공단 납부일과 안 맞는 전표"
        cnt[v] += 1; ws.append([v, d, s["no_acct"], t, "", amt(s), None, "82100 보험료" if v == "계정만" else None, amt(s) if v == "계정만" else None, None, None, None, None, why])
Y = PatternFill("solid", fgColor="FFF2CC")
for row in ws.iter_rows(min_row=2):
    for c in row[5:11]: c.number_format = "#,##0"
    if row[0].value == "확인필요":
        for c in row: c.fill = Y
for col, w in zip("ABCDEFGHIJKLMN", (9, 10, 6, 6, 9, 16, 18, 16, 16, 12, 14, 12, 10, 40)): ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"; out = "예수금나눔_미리보기.xlsx"; wb.save(out)
print(dict(cnt)); print("저장", out)
