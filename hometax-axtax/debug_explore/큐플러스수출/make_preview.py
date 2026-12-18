"""앞선 Asia Property 수출 전표 코드 + 인보이스·smbs 환율 → 미리보기(파일). 화면엔 자릿수만."""
import json, os
S = os.path.dirname(os.path.abspath(__file__))
rows = json.load(open(os.path.join(S, "qplus_export_rows_2026.json"), encoding="utf-8"))["rows"]
asia = [r for r in rows if r["nm_trade"].startswith("Asia Property")]
trade = {r["cd_trade"] for r in asia}
cr = {(b["cd_acctit"], b["nm_acctit"]) for r in asia for b in r["_bungae"] if b["nm_gubn"] == "대변"}
dr = {(b["cd_acctit"], b["nm_acctit"]) for r in asia for b in r["_bungae"] if b["nm_gubn"] == "차변"}
assert len(trade) == 1 and len(cr) == 1 and len(dr) == 1, (trade, cr, dr)
rate = json.load(open(os.path.join(S, "qplus_rates.json"), encoding="utf-8"))
inv = json.load(open(os.path.join(S, "qplus_invoices.json"), encoding="utf-8"))
plan = []
for v in inv:
    usd = int(v["usd_due"]); r = rate[v["date"]]; krw = round(usd * r)
    assert krw == int(round(usd * r * 100)) // 100   # 원 미만 없음
    plan.append(dict(date=v["date"], ty="16", good=f"Reported Costs ${usd:,}", qty=usd, rate=r, krw=krw,
                     trade=next(iter(trade)), bun="3", cr=next(iter(cr)), dr=next(iter(dr))))
json.dump(plan, open(os.path.join(S, "qplus_export_plan.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("거래처 코드", next(iter(trade)), "| 대변", next(iter(cr))[1], "| 차변", next(iter(dr))[1])
for p in plan:
    print(p["date"], "유형 16.수출 | 품명", p["good"], "| 수량(USD)", f"{p['qty']:,}", "| 환율", p["rate"],
          "| 공급가액", f"<{len(str(p['krw']))}자리>", "| 분개 3.혼합")
