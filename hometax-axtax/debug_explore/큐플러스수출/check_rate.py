"""앞선 수출 전표: 원화 ÷ 품명 달러 = 쓴 환율 → 전표일·전일 smbs 기준환율과 비교. 금액은 안 찍음."""
import json, re, sys
RAW = open(sys.argv[2], encoding="utf-8").read().strip()
rate = {k.replace(".", ""): float(v.replace(",", "")) for k, v in (x.split("=") for x in RAW.split(";"))}
days = sorted(rate)
d = json.load(open(sys.argv[1], encoding="utf-8"))
for r in d["rows"]:
    m = re.search(r"\$\s*([\d,]+)", r["nm_good"] or "")
    usd = float(m.group(1).replace(",", "")) if m else None
    dt = str(r["da_date"])
    imp = r["mn_mnam"] / usd if usd else None
    same = [k for k in days if usd and round(rate[k] * usd) == r["mn_mnam"]]
    print(dt, r["ty_mth2"], r["nm_trade"][:12], f"{r['nm_good'][:40]!r}", "분개", r["ty_bungae"],
          "| 쓴 환율", round(imp, 2) if imp else "-", "| 그날", rate.get(dt), "| 같은 환율 날:", same[:3],
          "| qty", r.get("qt_qty"), "단가칸", r.get("unit"))
