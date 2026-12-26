import json,sys,collections as C,re; sys.stdout.reconfigure(encoding="utf-8")
J=lambda n:json.load(open(n,encoding="utf-8")); L=J("ledger_1.json")
tb={r["cd_acctit"]:r for r in [x for x in J("tb.json") if "/account/" in x["url"]][0]["body"]["main_rows"] if r.get("gubun")==3} if isinstance([x for x in J("tb.json") if "/account/" in x["url"]][0]["body"],dict) and "main_rows" in [x for x in J("tb.json") if "/account/" in x["url"]][0]["body"] else {}
M=lambda x:re.sub(r"(\d{6})-?\d{7}",r"\1-*******",str(x or ""))
def rows(c): return [r for r in L.get(c,[]) if r.get("da_date") and r.get("cd_acctit")]
def op(c): return sum((r.get("mn_bungae_cha") or 0)-(r.get("mn_bungae_dae") or 0) for r in L.get(c,[]) if "이월" in str(r.get("nm_remark")) and not r.get("da_date"))
net=lambda r:(r.get("mn_bungae_cha") or 0)-(r.get("mn_bungae_dae") or 0)
