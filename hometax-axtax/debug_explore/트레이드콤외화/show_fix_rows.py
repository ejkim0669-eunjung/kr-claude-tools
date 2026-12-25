"""조사용(읽기만): 9/1·9/3·10/2·10/6·10/8 엔화 계좌 관련 전표 줄 전체 칸."""
import json, sys, os
sys.stdout.reconfigure(encoding="utf-8")
L = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gl_0601_1031.json"), encoding="utf-8"))
D = ("20260901", "20260903", "20261002", "20261006", "20261008")
key = lambda r: (str(r["da_date"]), str(r.get("no_acct") or r.get("no_slip") or r.get("sq_acttax") or ""))
print("번호 칸 후보:", {k: v for k, v in L[0].items() if any(s in k for s in ("no_", "sq_", "key", "dt_"))})
hit = {key(r) for r in L if str(r["da_date"]) in D and r.get("cd_trade") == "0000098003"}
for r in L:
    if key(r) in hit:
        print({k: v for k, v in r.items() if v not in (None, "", 0, "0") and k not in ("dummyForSort", "day", "lineInsert")})
