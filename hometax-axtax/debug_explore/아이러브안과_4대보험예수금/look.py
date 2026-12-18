import json, sys, collections
sys.stdout.reconfigure(encoding="utf-8")
R = json.load(open("일반전표_2026.json", encoding="utf-8"))
kw = ("보험", "연금", "건강", "고용", "예수", "요양")
slips = collections.defaultdict(list)
for r in R: slips[(str(r["da_date"]), r["no_acct"])].append(r)
for k, ls in sorted(slips.items()):
    if any(any(w in str(r.get(f) or "") for w in kw for f in ("nm_acctit", "nm_remark", "nm_trade")) for r in ls):
        if not any("예수" in str(r.get("nm_acctit")) and str(r["ty_gubn"]) in ("1","3") for r in ls) and not any(w in str(r.get("nm_remark") or "") for w in ("건강","연금","고용")): continue
        print(k, " | ".join(f"{'차' if str(r['ty_gubn']) in ('1','3') else '대'} {r['cd_acctit']}{r['nm_acctit']}/{r.get('nm_trade') or ''}/{r.get('nm_remark') or ''}/{int(r.get('mn_bungae1') or r.get('mn_bungae2') or 0)}" for r in ls))
