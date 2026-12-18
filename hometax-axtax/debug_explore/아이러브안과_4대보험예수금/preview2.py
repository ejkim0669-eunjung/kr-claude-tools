# 확인필요 중 4개 나눔 미리보기(읽기만) — 2026-12-16 사용자 '4개 미리보기'
# 3월분 건강: 근로자 몫 = 3월 급여 정규 건강+요양 예수만(기타예수금 마이너스 줄 제외) / 4월분 고용: 4월 급여 고용 예수 그대로
# 연금 6·7월분: 카드 금액이 공단 납부액과 다름 → 수수료 = 카드×0.8/100.8, 비용 = 카드 − 수수료 − 근로자 몫
import json, sys, csv, openpyxl
from openpyxl.styles import PatternFill
sys.stdout.reconfigure(encoding="utf-8")
R = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)
def edi(k, ym): return sum(int(a["보험료"]) for a in csv.DictReader(open(f"납부내역_{k}.csv", encoding="utf-8")) if a["보험료월"] == ym)
def pay(tr, ym, rems): return sum(amt(r) for r in R if r["cd_acctit"] == "25400" and str(r["ty_gubn"]) in ("2", "4") and r.get("nm_trade") == tr
                                  and str(r["da_date"])[:6] == ym.replace("-", "") and r.get("nm_remark") in rems)
def card(d, no):
    s = [r for r in R if str(r["da_date"]) == d and str(r["no_acct"]) == no]
    dr = [r for r in s if str(r["ty_gubn"]) == "3"]
    assert len(dr) == 1 and dr[0]["cd_acctit"] == "25400", f"{d}-{no} 차변 모양 다름"
    return amt(dr[0])
J = [("20260410", "11", "건강", "2026-03", "건강보험", ("급여지급시 건강보험예수", "급여지급시 장기요양보험예수"), "81100 복리후생비", "edi"),
     ("20260511", "9", "고용", "2026-04", "고용보험", ("급여지급시 고용보험예수",), "82100 보험료", "edi"),
     ("20260710", "13", "연금", "2026-06", "국민연금", ("급여지급시 국민연금예수",), "81700 세금과공과금", "card"),
     ("20260810", "12", "연금", "2026-07", "국민연금", ("급여지급시 국민연금예수",), "81700 세금과공과금", "card")]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "미리보기"
ws.append(["판정", "전표일", "번호", "보험", "보험료월", "지금(예수금 차변)", "→ 25400 예수금(근로자)", "→ 비용 계정", "→ 비용(회사·원장)", "→ 81700 연체금", "→ 83100 카드수수료", "나눈 합 = 지금?", "회사·원장 비율", "사유"])
for d, no, k, ym, tr, rems, acct, how in J:
    c = card(d, no); P = pay(tr, ym, rems); E = edi(k, ym)
    fee = c - E if how == "edi" else round(c * 0.008 / 1.008)
    ex = c - fee - P
    why = {"건강": "근로자 몫 = 정규 건강+요양 예수만(3월 급여 기타예수금 마이너스 3줄은 따로 확인)",
           "고용": "4월 고지에 고용 정산분 포함 → 회사 몫 비율 높음",
           "연금": f"카드 금액≠공단 납부액(공단 {len(str(E))}자리) → 수수료 = 카드×0.8/100.8"}[k]
    ws.append(["나눔", d, no, k, ym, c, P, acct, ex, None, fee, P + ex + fee == c, round(ex / (c - fee), 3), why])
    print(d, no, k, ym, "합같음" if P + ex + fee == c else "합다름", "비율", round(ex / (c - fee), 3), "수수료율", round(fee / (c - fee), 4), "근로자", len(str(P)), "자리")
for row in ws.iter_rows(min_row=2):
    for x in row[5:11]: x.number_format = "#,##0"
for col, w in zip("ABCDEFGHIJKLMN", (9, 10, 6, 6, 9, 16, 18, 16, 16, 12, 14, 12, 10, 60)): ws.column_dimensions[col].width = w
wb.save("예수금나눔_미리보기2.xlsx"); print("저장 예수금나눔_미리보기2.xlsx")
